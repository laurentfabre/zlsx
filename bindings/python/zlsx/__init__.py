"""py-zlsx — Python binding over the zlsx xlsx reader/writer library.

Quick start::

    import zlsx

    with zlsx.open("workbook.xlsx") as book:
        print(book.sheets)            # list[str]
        for row in book.sheet(0).rows():
            ...

The binding talks to ``libzlsx`` via ctypes — no Python interpreter floor
beyond ctypes itself (stdlib). On Homebrew, the dylib ships alongside
``brew install laurentfabre/zlsx/zlsx``; other platforms can set
``ZLSX_LIBRARY=/path/to/libzlsx.{so,dylib,dll}``.

Cell type mapping (``zlsx_cell_tag_t`` → Python):
    empty   → None
    string  → str  (UTF-8)
    integer → int  (never rounded)
    number  → float
    boolean → bool

A formula cell arrives as its cached value (``None`` when the file
stores none) and an error cell (``#DIV/0!``, ``#N/A``, …) as the
literal ``str``; the row iterator's :meth:`Rows.formula_strings`,
:meth:`Rows.formula_refs` and :meth:`Rows.error_strings` tell them
apart (libzlsx 0.9.0+).
"""

from __future__ import annotations

import contextlib
import ctypes
import functools
import os
import threading
import time
from datetime import datetime as _datetime
from pathlib import Path
from typing import Iterator, List, Optional, Sequence, Tuple, Union

from . import _ffi

__version__ = "0.10.0"
"""Python-package version. Tracks the Zig library's major+minor; the patch
level may drift when the binding ships a Python-only fix."""

__all__ = [
    "open_lazy",
    "open_sst_lazy",
    "open",
    "open_bytes",
    "write",
    "Book",
    "Sheet",
    "Rows",
    "Writer",
    "SheetWriter",
    "Style",
    "BorderSide",
    "CellRef",
    "MergeRange",
    "Hyperlink",
    "DataValidation",
    "RichRun",
    "Font",
    "Fill",
    "Border",
    "Alignment",
    "Comment",
    "Dxf",
    "CF_OPERATORS",
    "to_excel_serial",
    "read",
    "ZlsxError",
    "Editor",
    "edit",
    "Embeddings",
    "EmbeddingsStripped",
    "Coverage",
    "embeddings",
    "ZlsxFormulaRefusal",
    "ZlsxRefusal",
    "pivots",
    "defined_names",
    "conditional_formats",
    "anchors",
    "sheet_props",
    "calc_props",
    "FormulaSpec",
    "RecalcOptions",
    "RecalcReport",
    "CensusEntry",
    "Resolved",
    "EvalResult",
    "Matrix",
    "ExcelError",
    "engine_fingerprint",
]


# ─── Styles (Phase 3b) ─────────────────────────────────────────────────
#
# `Style` is a dataclass that mirrors the Zig writer's Style struct. Keep
# fields additive — openpyxl-parity fields land in subsequent releases
# (alignment, fills, borders, number formats, etc).

from dataclasses import dataclass, field
from typing import Literal, Optional


HAlignLiteral = Literal[
    "general", "left", "center", "right", "fill",
    "justify", "centerContinuous", "distributed",
]
PatternTypeLiteral = Literal[
    "none", "solid", "gray125", "gray0625", "darkGray", "mediumGray",
    "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp",
    "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical",
    "lightDown", "lightUp", "lightGrid", "lightTrellis",
]
BorderStyleLiteral = Literal[
    "none", "thin", "medium", "dashed", "dotted", "thick", "double",
    "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
    "mediumDashDotDot", "slantDashDot",
]

_HALIGN_VALUES = {
    "general": 0, "left": 1, "center": 2, "right": 3,
    "fill": 4, "justify": 5, "centerContinuous": 6, "distributed": 7,
}

_PATTERN_VALUES = {
    "none": 0, "solid": 1, "gray125": 2, "gray0625": 3,
    "darkGray": 4, "mediumGray": 5, "lightGray": 6,
    "darkHorizontal": 7, "darkVertical": 8, "darkDown": 9, "darkUp": 10,
    "darkGrid": 11, "darkTrellis": 12,
    "lightHorizontal": 13, "lightVertical": 14, "lightDown": 15,
    "lightUp": 16, "lightGrid": 17, "lightTrellis": 18,
}

_BORDER_STYLE_VALUES = {
    "none": 0, "thin": 1, "medium": 2, "dashed": 3, "dotted": 4,
    "thick": 5, "double": 6, "hair": 7, "mediumDashed": 8, "dashDot": 9,
    "mediumDashDot": 10, "dashDotDot": 11, "mediumDashDotDot": 12,
    "slantDashDot": 13,
}


@dataclass(frozen=True)
class BorderSide:
    """A single edge of a cell border. ``style="none"`` means no line;
    ``color_argb`` is optional (None = OOXML default / auto)."""
    style: BorderStyleLiteral = "none"
    color_argb: Optional[int] = None


@dataclass(frozen=True)
class Style:
    """A cell-style specification. Pass an instance to
    :meth:`Writer.add_style` and use the returned index with
    :meth:`SheetWriter.write_row`'s ``styles`` argument.

    Fields mirror the Zig Style struct. ``None`` means "unset (OOXML
    default)"; concrete values emit the corresponding XML attributes.
    Colour fields (``font_color_argb``, ``fill_fg_argb``,
    ``fill_bg_argb``) are packed ARGB (0xAARRGGBB); for fully opaque
    red use ``0xFFFF0000``.

    For a solid yellow highlight: ``Style(fill_pattern="solid",
    fill_fg_argb=0xFFFFFF00)``.
    """

    font_bold: bool = False
    font_italic: bool = False
    font_size: Optional[float] = None
    font_name: Optional[str] = None
    font_color_argb: Optional[int] = None
    alignment_horizontal: HAlignLiteral = "general"
    wrap_text: bool = False
    fill_pattern: PatternTypeLiteral = "none"
    fill_fg_argb: Optional[int] = None
    fill_bg_argb: Optional[int] = None
    # Borders — each side is a BorderSide; defaults emit nothing.
    # ``border_diagonal`` plus ``diagonal_up`` / ``diagonal_down`` control
    # the diagonal line (style gates rendering, the flags choose direction).
    border_left: "BorderSide" = field(default_factory=BorderSide)
    border_right: "BorderSide" = field(default_factory=BorderSide)
    border_top: "BorderSide" = field(default_factory=BorderSide)
    border_bottom: "BorderSide" = field(default_factory=BorderSide)
    border_diagonal: "BorderSide" = field(default_factory=BorderSide)
    diagonal_up: bool = False
    diagonal_down: bool = False
    # OOXML number format string (e.g. "0.00", "m/d/yyyy", "$#,##0.00").
    # None = General. Custom formats register at numFmtId >= 164 and
    # dedup across styles.
    number_format: Optional[str] = None


@dataclass(frozen=True)
class Dxf:
    """A differential format — font / fill / border overrides applied
    when a conditional-format rule matches. Register on the workbook
    via :meth:`Writer.add_dxf` to receive a ``dxf_id`` that
    :meth:`SheetWriter.add_conditional_format_cell_is` /
    :meth:`…_expression` can reference.

    Supported fields (iter49):
      - bold / italic / font color / font size
      - solid fill color
      - per-side borders (left / right / top / bottom)
    """
    font_bold: bool = False
    font_italic: bool = False
    font_color_argb: Optional[int] = None
    font_size: Optional[float] = None
    fill_fg_argb: Optional[int] = None
    border_left: "BorderSide" = field(default_factory=lambda: BorderSide())
    border_right: "BorderSide" = field(default_factory=lambda: BorderSide())
    border_top: "BorderSide" = field(default_factory=lambda: BorderSide())
    border_bottom: "BorderSide" = field(default_factory=lambda: BorderSide())


class ZlsxError(RuntimeError):
    """Raised when the zlsx C ABI returns an error. ``args[0]`` is the
    null-terminated diagnostic written into the error buffer by the
    library."""


_ERR_BUF_LEN = 256

# `zlsx_sheet_state` codes → the OOXML spelling `zlsx list-sheets`
# prints (`<sheet state="…">`); the header's ZLSX_SHEET_STATE_* order.
_SHEET_STATE_NAMES = {0: "visible", 1: "hidden", 2: "veryHidden"}


def _decode_err(buf: ctypes.Array) -> str:
    return bytes(buf.value).decode("utf-8", errors="replace")


# DataValidation kind / operator code tables mirror the C ABI constants
# (see zlsx.h ZLSX_DV_KIND_* / ZLSX_DV_OP_*). Kept as plain dicts rather
# than Enums so callers can compare against simple strings.
_DV_KIND_FROM_CODE = {
    0: "list",
    1: "whole",
    2: "decimal",
    3: "date",
    4: "time",
    5: "text_length",
    6: "custom",
    7: "unknown",
}
_DV_OP_FROM_CODE = {
    0: "between",
    1: "not_between",
    2: "equal",
    3: "not_equal",
    4: "less_than",
    5: "less_than_or_equal",
    6: "greater_than",
    7: "greater_than_or_equal",
    # 0xFFFFFFFF → None (handled by dict.get returning None)
}


def _read_dv_formula(fn, handle, sheet_idx: int, dv_idx: int) -> str:
    """Call a `zlsx_data_validation_formulaN` getter and return the
    decoded string ("" on -1 or zero length). Shared by formula1 /
    formula2 paths."""
    ptr = ctypes.POINTER(ctypes.c_ubyte)()
    length = ctypes.c_size_t(0)
    rc = fn(handle, sheet_idx, dv_idx, ctypes.byref(ptr), ctypes.byref(length))
    if rc != 0 or length.value == 0:
        return ""
    return ctypes.string_at(ptr, length.value).decode("utf-8", errors="replace")


def _check_argb(name: str, value) -> int:
    """Validate an ARGB colour is in the u32 range. ctypes.c_uint32
    would silently mask a value like 0x1FFFFFFFF into 0xFFFFFFFF — a
    user typo that'd ship the wrong colour without warning. Range-
    check upfront and raise a ValueError that names the field."""
    if value is None:
        return 0
    v = int(value)
    if v < 0 or v > 0xFFFFFFFF:
        raise ValueError(
            f"{name} must be a 32-bit ARGB integer in [0, 0xFFFFFFFF], got {value!r}"
        )
    return v


def _cell_to_py(cell: _ffi.Cell) -> Union[None, str, int, float, bool]:
    tag = cell.tag
    if tag == _ffi.CELL_EMPTY:
        return None
    if tag == _ffi.CELL_STRING:
        if cell.str_len == 0:
            return ""
        raw = ctypes.string_at(cell.str_ptr, cell.str_len)
        return raw.decode("utf-8", errors="replace")
    if tag == _ffi.CELL_INTEGER:
        return cell.i
    if tag == _ffi.CELL_NUMBER:
        return cell.f
    if tag == _ffi.CELL_BOOLEAN:
        return bool(cell.b)
    # Defensive fallback for an ABI bump that adds a tag we don't know.
    return None


# ─── Reader metadata dataclasses ──────────────────────────────────────
#
# Mirror the Zig public types: column is 0-based (A=0), row is 1-based
# (row1=1). Immutable because Book.merged_ranges / Book.hyperlinks
# returns views into the library's internal buffers — any mutation
# users do here shouldn't leak back into other callers' view.


@dataclass(frozen=True)
class CellRef:
    """A1-style cell reference as `(col, row)`. ``col`` is 0-based
    (A=0, B=1, …); ``row`` is 1-based (row 1 is the first row)."""
    col: int
    row: int


@dataclass(frozen=True)
class MergeRange:
    """A rectangular merged cell range. ``top_left`` is component-wise
    ≤ ``bottom_right``; both corners are inclusive."""
    top_left: CellRef
    bottom_right: CellRef


@dataclass(frozen=True)
class Hyperlink:
    """An external-URL or internal-target hyperlink attached to a
    cell or cell range. ``url`` is the resolved ``Target`` from the
    sheet's rels file with XML entities decoded (``&amp;`` → ``&``,
    ``&apos;`` → ``'``, etc.) — ready to use as-is. ``location``
    carries the internal target (e.g. ``"Sheet2!A1"``) for
    ``<hyperlink location="…"/>`` entries (also decoded); it is
    empty for external links. Exactly one of ``url`` / ``location``
    is non-empty for any well-formed source. Requires libzlsx
    0.2.7+ to populate ``location`` — older dylibs leave it
    empty; libzlsx 0.2.10+ decodes XML entities (older dylibs
    surfaced the raw escaped form)."""
    top_left: CellRef
    bottom_right: CellRef
    url: str
    location: str = ""


@dataclass(frozen=True)
class DataValidation:
    """A data validation (dropdown / numeric / date / time / text-length
    / custom) on a cell or range.

    ``kind`` is one of ``"list"``, ``"whole"``, ``"decimal"``,
    ``"date"``, ``"time"``, ``"text_length"``, ``"custom"``, or
    ``"unknown"`` (forward-compat with generators that introduce new
    types).

    ``op`` is one of ``"between"``, ``"not_between"``, ``"equal"``,
    ``"not_equal"``, ``"less_than"``, ``"less_than_or_equal"``,
    ``"greater_than"``, ``"greater_than_or_equal"``, or ``None`` when
    the source had no ``operator=`` attribute (list / custom
    validations, or numeric with an omitted operator).

    ``values`` is populated for list-kind validations only (parsed
    from the literal quoted CSV in ``formula1``). Range-reference
    lists (``$A$1:$A$10``) come through as an empty tuple — callers
    can still read ``formula1`` to resolve the range themselves.

    ``formula1`` / ``formula2`` hold the entity-decoded formula
    content for non-list validations. ``formula2`` is populated only
    for ``between`` / ``not_between`` operators. All strings are
    decoded (``R&D`` not ``R&amp;D``)."""
    top_left: CellRef
    bottom_right: CellRef
    values: tuple[str, ...]
    kind: str = "list"
    op: str | None = None
    formula1: str = ""
    formula2: str = ""


@dataclass(frozen=True)
class RichRun:
    """A single formatting run inside a shared-string entry. Excel
    emits rich-text via ``<si><r><rPr/>...<t/></r>...</si>`` where
    every ``<r>`` can carry its own font properties.

    ``color_argb`` is the ARGB color from ``<color rgb="AARRGGBB"/>``
    or ``None`` when the run uses a theme color (not resolved today)
    or no color at all. ``size`` is in points, ``None`` when absent.
    ``font_name`` is ``""`` when the run had no ``<rFont val="…"/>``.
    The color / size / font fields require libzlsx 0.2.6+ — on older
    libraries they stay at their defaults."""
    text: str
    bold: bool = False
    italic: bool = False
    color_argb: int | None = None
    size: float | None = None
    font_name: str = ""


@dataclass(frozen=True)
class Font:
    """Cell-level font properties resolved via ``Book.cell_font(style_idx)``.
    Shape mirrors :class:`RichRun` minus ``text``. Theme colors aren't
    resolved — only explicit ``<color rgb="AARRGGBB"/>`` populates
    ``color_argb``."""
    bold: bool = False
    italic: bool = False
    color_argb: int | None = None
    size: float | None = None
    name: str = ""


@dataclass(frozen=True)
class Fill:
    """Cell-level fill properties resolved via ``Book.cell_fill(style_idx)``.
    ``pattern`` is the OOXML patternType attribute (``"none"``,
    ``"solid"``, ``"darkDown"``, …). ``fg_color_argb`` /
    ``bg_color_argb`` are ``None`` when the source used a theme or
    indexed color (not resolved today)."""
    pattern: str = "none"
    fg_color_argb: int | None = None
    bg_color_argb: int | None = None


@dataclass(frozen=True)
class Comment:
    """A cell comment / note parsed from ``xl/comments*.xml``.
    ``top_left`` points at the commented cell. ``author`` resolves
    through the ``<authors>`` table; ``text`` is always the
    concatenated plain-text body. ``runs`` is populated when the
    source body used ``<r><rPr>`` formatting (iter53); ``None`` for
    plain-text comments — the zero-overhead common case. All
    strings are entity-decoded."""
    top_left: CellRef
    author: str
    text: str
    runs: "tuple[RichRun, ...] | None" = None


@dataclass(frozen=True)
class Border:
    """Cell border resolved via ``Book.cell_border(style_idx)``.
    Every side is always present; absent sides have ``style=""``.
    Reuses the writer-side :class:`BorderSide` so read and write
    round-trip through the same type."""
    left: "BorderSide" = field(default_factory=lambda: BorderSide())
    right: "BorderSide" = field(default_factory=lambda: BorderSide())
    top: "BorderSide" = field(default_factory=lambda: BorderSide())
    bottom: "BorderSide" = field(default_factory=lambda: BorderSide())
    diagonal: "BorderSide" = field(default_factory=lambda: BorderSide())


@dataclass(frozen=True)
class Alignment:
    """Cell alignment resolved via ``Book.cell_alignment(style_idx)``.

    ``horizontal`` mirrors the OOXML ``<alignment horizontal="…">``
    enum value (``"left"``, ``"center"``, ``"right"``, etc.). When
    the cell uses the default ``"general"`` alignment (which the
    OOXML emitter omits), ``horizontal`` is the empty string.
    """
    horizontal: str = ""
    wrap_text: bool = False


# ─── Book ─────────────────────────────────────────────────────────────


def _serialized(method):
    """Run ``method`` under the book's lock. The C library does not lock
    a handle (its same-handle rule is the caller's), and ctypes releases
    the GIL around every foreign call, so two Python threads sharing one
    :class:`Book` reach the library concurrently; on a :func:`open_lazy`
    book a first touch of a sheet mutates the handle and a concurrent
    per-sheet read on another sheet is a crash, and a close under any
    call frees the state the call is reading. The lock covers every
    call that dereferences the book's handle — the per-sheet loads and
    getters, the workbook-wide getters, the iterator and matrix openers,
    :meth:`Book.close`; a :class:`Rows` iteration is unlocked — one
    iterator per thread, and it outlives a close through the C refcount —
    except on a :func:`open_sst_lazy` book, where each row's read or
    skip takes the lock too (a first touch of a shared string mutates
    the handle)."""
    @functools.wraps(method)
    def wrapper(self, *args, **kwargs):
        with self._lock:
            return method(self, *args, **kwargs)
    return wrapper


class Book:
    """A workbook handle. Use :func:`zlsx.open` (every sheet loaded at
    open, the file released before it returns), :func:`zlsx.open_bytes`,
    :func:`zlsx.open_lazy` (sheets loaded on first touch; see
    :attr:`lazy`) or :func:`zlsx.open_sst_lazy` (shared strings decoded
    on first touch; see :attr:`sst_lazy`) to construct one.

    Also usable as a context manager; exit closes the handle::

        with zlsx.open("file.xlsx") as book:
            ...
    """

    def __init__(self, path: Union[str, Path]):
        self._handle = None
        self._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        path_bytes = str(path).encode("utf-8")
        handle = _ffi.lib.zlsx_book_open(path_bytes, self._err, _ERR_BUF_LEN)
        if not handle:
            raise ZlsxError(f"zlsx_book_open({path!r}): {_decode_err(self._err)}")
        self._attach(handle)

    def _attach(self, handle, lazy: bool = False, sst_lazy: bool = False) -> None:
        """Adopt an already-open C handle and cache sheet names — most
        callers enumerate them, and the list is short (<10 in typical
        workbooks). Shared by the path, buffer and the two lazy
        constructors."""
        self._handle = handle
        # Re-entrant: `Sheet.read_all` and the iterator constructors take
        # it from inside methods that already hold it.
        self._lock = threading.RLock()
        #: ``True`` for a book from :func:`open_lazy` — its sheets load on
        #: first touch (:meth:`preload_sheet`, :meth:`stream_sheet`,
        #: :meth:`Sheet.rows`, :meth:`Sheet.read_all`) and the file stays open until the last
        #: handle closes; ``False`` for :func:`open` / :func:`open_bytes`,
        #: whose sheets are all loaded before the constructor returns.
        #: Threads may share a book, lazy or eager: every call on the
        #: book — the per-sheet loads and getters, the workbook-wide
        #: getters, the iterator and matrix openers, :meth:`close` — is
        #: serialised by a per-book lock (see :func:`open_lazy`); a
        #: :class:`Rows` is one thread's.
        self.lazy: bool = lazy
        #: ``True`` for a book from :func:`open_sst_lazy` — every sheet
        #: loaded and the file released at open, the shared-string table
        #: indexed and each entry decoded on first touch
        #: (:meth:`shared_string_at`, a row that resolves to it); ``False``
        #: for every other opener, whose table is decoded at open. A
        #: :class:`Rows` over such a book takes the per-book lock for each
        #: row it yields or skips.
        self.sst_lazy: bool = sst_lazy
        count = _ffi.lib.zlsx_sheet_count(self._handle)
        self.sheets: list[str] = []
        name_buf = ctypes.create_string_buffer(256)
        for i in range(count):
            full = _ffi.lib.zlsx_sheet_name(self._handle, i, name_buf, len(name_buf))
            if full >= len(name_buf):
                # Library reported a longer name than fit — grow and retry.
                name_buf = ctypes.create_string_buffer(full + 1)
                _ffi.lib.zlsx_sheet_name(self._handle, i, name_buf, len(name_buf))
            self.sheets.append(name_buf.value.decode("utf-8", errors="replace"))

    @_serialized
    def _sheet_index(self, selector: Union[int, str]) -> int:
        """Resolve a 0-based index or a name to the index — the one
        selector rule :meth:`sheet` and :meth:`sheet_state` share
        (``IndexError`` / ``KeyError`` / ``TypeError``)."""
        if not self._handle:
            raise ZlsxError("Book is closed")
        if isinstance(selector, int):
            if selector < 0 or selector >= len(self.sheets):
                raise IndexError(
                    f"sheet index {selector} out of range (workbook has {len(self.sheets)})"
                )
            return selector
        if isinstance(selector, str):
            name_bytes = selector.encode("utf-8")
            idx = _ffi.lib.zlsx_sheet_index_by_name(
                self._handle, name_bytes, len(name_bytes)
            )
            if idx < 0:
                raise KeyError(f"no sheet named {selector!r}")
            return idx
        raise TypeError(
            f"sheet selector must be int or str, got {type(selector).__name__}"
        )

    def sheet(self, selector: Union[int, str]) -> "Sheet":
        """Select a sheet by 0-based index or by name."""
        return Sheet(self, self._sheet_index(selector))

    @_serialized
    def sheet_state(self, selector: Union[int, str]) -> str:
        """Visibility of one sheet, by 0-based index or by name:
        ``"visible"``, ``"hidden"`` (Excel's *Hide*) or ``"veryHidden"``
        (unreachable from Excel's UI — only VBA / the object model
        reveals such a sheet, so this is how a caller scanning a
        workbook learns it exists). The ``<sheet state="…">`` attribute
        as the reader modelled it, spelled as ``zlsx list-sheets``
        prints it; a missing or unrecognised ``state`` reads as
        ``"visible"``, the schema default. Hidden sheets stay in
        :attr:`sheets` and read like any other. Requires libzlsx 0.9.0+
        (``zlsx_sheet_state``)."""
        # The selector rule first, the probe second — a closed book or a
        # bad selector is the same error whatever dylib is loaded (the
        # `merged_ranges` order).
        idx = self._sheet_index(selector)
        if not _ffi._HAS_SHEET_STATE:
            raise RuntimeError(
                "loaded libzlsx does not expose sheet_state (requires 0.9.0+); "
                "upgrade libzlsx"
            )
        code = _ffi.lib.zlsx_sheet_state(self._handle, idx)
        if code == -1:
            # The export's one out-of-range code — unreachable through
            # `_sheet_index`'s bound unless `sheets` was mutated behind the
            # binding; keep the selector contract even then. That bound is
            # the only guard: ctypes wraps a negative int silently under a
            # `c_uint32` argtype. Any other unknown code falls through to
            # the "newer library" error below.
            raise IndexError(
                f"sheet index {idx} out of range (libzlsx reports {code})"
            )
        try:
            return _SHEET_STATE_NAMES[code]
        except KeyError:
            # A code this binding does not know — a newer library.
            raise ZlsxError(f"zlsx_sheet_state({idx}) returned {code}") from None

    @_serialized
    def preload_sheet(self, selector: Union[int, str]) -> None:
        """Load one sheet now — its XML and side indices — so
        :meth:`merged_ranges`, :meth:`hyperlinks`, :meth:`data_validations`
        and :meth:`comments` answer for it without a row iteration. Only a
        :func:`open_lazy` book has anything to load; on :func:`open` /
        :func:`open_bytes` books every sheet already is, and the call is
        a no-op. Idempotent. ``selector`` is a 0-based index or a name
        under :meth:`sheet`'s rule (``IndexError`` / ``KeyError`` /
        ``TypeError``); an archive or sheet-part failure raises
        :class:`ZlsxError` named after the reader's error. Requires
        libzlsx 0.9.0+ (``zlsx_book_preload_sheet``)."""
        # The selector rule first, the probe second — a closed book or a
        # bad selector is the same error whatever dylib is loaded (the
        # `sheet_state` order).
        idx = self._sheet_index(selector)
        if not _ffi._HAS_LAZY_SHEETS:
            raise RuntimeError(
                "loaded libzlsx does not expose preload_sheet (requires 0.9.0+); "
                "upgrade libzlsx"
            )
        rc = _ffi.lib.zlsx_book_preload_sheet(self._handle, idx, self._err, _ERR_BUF_LEN)
        if rc != _ffi.ZLSX_OK:
            raise ZlsxError(f"zlsx_book_preload_sheet({idx}): {_decode_err(self._err)}")

    @_serialized
    def stream_sheet(self, selector: Union[int, str]) -> "Rows":
        """A row iterator over one sheet, by 0-based index or by name —
        :meth:`Sheet.rows` through ``zlsx_book_stream_sheet``, the
        status-contract opener: on a :func:`open_lazy` book the sheet is
        loaded on first touch here (an archive or sheet-part failure
        raises :class:`ZlsxError` named after the reader's error); on an
        eager book it is the same iterator :meth:`Sheet.rows` returns.
        The iterator holds its own reference, so the book may be closed
        while it is being read. Requires libzlsx 0.9.0+."""
        idx = self._sheet_index(selector)
        if not _ffi._HAS_LAZY_SHEETS:
            raise RuntimeError(
                "loaded libzlsx does not expose stream_sheet (requires 0.9.0+); "
                "upgrade libzlsx"
            )
        handle = _ffi.rows_handle()
        rc = _ffi.lib.zlsx_book_stream_sheet(
            self._handle, idx, ctypes.byref(handle), self._err, _ERR_BUF_LEN
        )
        if rc != _ffi.ZLSX_OK:
            raise ZlsxError(f"zlsx_book_stream_sheet({idx}): {_decode_err(self._err)}")
        return Rows(self, idx, _handle=handle.value)

    @_serialized
    def merged_ranges(self, sheet_idx: int) -> list[MergeRange]:
        """Merged cell ranges declared in sheet ``sheet_idx``'s
        ``<mergeCells>`` block. Returns an empty list for sheets
        without merges — and, on a :func:`open_lazy` book, for a sheet
        not yet loaded (:meth:`preload_sheet` or a row iteration loads
        it)."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_READER_META:
            raise RuntimeError(
                "loaded libzlsx does not expose merged_ranges (requires 0.2.5+); "
                "upgrade libzlsx"
            )
        count = _ffi.lib.zlsx_merged_range_count(self._handle, sheet_idx)
        out: list[MergeRange] = []
        mr = _ffi.CMergeRange()
        for i in range(count):
            rc = _ffi.lib.zlsx_merged_range_at(self._handle, sheet_idx, i, ctypes.byref(mr))
            if rc != 0:
                # Defensive: count/at-index race shouldn't happen, but skip
                # gracefully rather than surface an internal error.
                continue
            out.append(MergeRange(
                top_left=CellRef(col=mr.top_left_col, row=mr.top_left_row),
                bottom_right=CellRef(col=mr.bottom_right_col, row=mr.bottom_right_row),
            ))
        return out

    @_serialized
    def hyperlinks(self, sheet_idx: int) -> list[Hyperlink]:
        """Hyperlinks declared on sheet ``sheet_idx``, resolved through
        the sheet's ``_rels/sheet{N}.xml.rels`` file. Both external
        (``url``) and internal (``location``) targets are returned;
        for any well-formed source exactly one is non-empty. Returns
        an empty list for sheets without a ``<hyperlinks>`` block — and,
        on a :func:`open_lazy` book, for a sheet not yet loaded.
        Requires libzlsx 0.2.7+ to populate ``location``; older dylibs
        return ``location=""`` for every entry."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_READER_META:
            raise RuntimeError(
                "loaded libzlsx does not expose hyperlinks (requires 0.2.5+); "
                "upgrade libzlsx"
            )
        count = _ffi.lib.zlsx_hyperlink_count(self._handle, sheet_idx)
        out: list[Hyperlink] = []
        hl = _ffi.CHyperlink()
        loc_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        loc_len = ctypes.c_size_t(0)
        for i in range(count):
            rc = _ffi.lib.zlsx_hyperlink_at(self._handle, sheet_idx, i, ctypes.byref(hl))
            if rc != 0:
                continue
            url = ctypes.string_at(hl.url_ptr, hl.url_len).decode("utf-8", errors="replace")
            location = ""
            if _ffi._HAS_HYPERLINK_LOCATION:
                rc_loc = _ffi.lib.zlsx_hyperlink_location_at(
                    self._handle, sheet_idx, i,
                    ctypes.byref(loc_ptr), ctypes.byref(loc_len),
                )
                if rc_loc == 0 and loc_len.value > 0:
                    location = ctypes.string_at(loc_ptr, loc_len.value).decode("utf-8", errors="replace")
            out.append(Hyperlink(
                top_left=CellRef(col=hl.top_left_col, row=hl.top_left_row),
                bottom_right=CellRef(col=hl.bottom_right_col, row=hl.bottom_right_row),
                url=url,
                location=location,
            ))
        return out

    @_serialized
    def comments(self, sheet_idx: int) -> list[Comment]:
        """Cell comments declared on sheet ``sheet_idx`` (from
        ``xl/comments*.xml`` discovered via the sheet's rels).
        Returns an empty list for sheets without a comments part — and,
        on a :func:`open_lazy` book, for a sheet not yet loaded.
        Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_COMMENTS:
            raise RuntimeError(
                "loaded libzlsx does not expose comments "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        count = _ffi.lib.zlsx_comment_count(self._handle, sheet_idx)
        out: list[Comment] = []
        cc = _ffi.CComment()
        for i in range(count):
            rc = _ffi.lib.zlsx_comment_at(self._handle, sheet_idx, i, ctypes.byref(cc))
            if rc != 0:
                continue
            author = ""
            if cc.author_len > 0:
                author = ctypes.string_at(cc.author_ptr, cc.author_len).decode(
                    "utf-8", errors="replace"
                )
            text = ""
            if cc.text_len > 0:
                text = ctypes.string_at(cc.text_ptr, cc.text_len).decode(
                    "utf-8", errors="replace"
                )
            # iter53: surface rich-text runs when the comment body
            # used <r><rPr> formatting. Plain-text bodies have 0 runs
            # → runs=None so callers don't see a misleading tuple.
            runs_tuple: "tuple[RichRun, ...] | None" = None
            if _ffi._HAS_COMMENT_RUNS:
                rcount = _ffi.lib.zlsx_comment_run_count(self._handle, sheet_idx, i)
                if rcount > 0:
                    rlist: list[RichRun] = []
                    text_ptr = ctypes.POINTER(ctypes.c_ubyte)()
                    text_len = ctypes.c_size_t(0)
                    bold = ctypes.c_uint8(0)
                    italic = ctypes.c_uint8(0)
                    for r in range(rcount):
                        rc2 = _ffi.lib.zlsx_comment_run_at(
                            self._handle, sheet_idx, i, r,
                            ctypes.byref(text_ptr),
                            ctypes.byref(text_len),
                            ctypes.byref(bold),
                            ctypes.byref(italic),
                        )
                        if rc2 != 0:
                            continue
                        rlist.append(RichRun(
                            text=ctypes.string_at(text_ptr, text_len.value).decode(
                                "utf-8", errors="replace"
                            ),
                            bold=bool(bold.value),
                            italic=bool(italic.value),
                        ))
                    runs_tuple = tuple(rlist)
            out.append(Comment(
                top_left=CellRef(col=cc.cell_col, row=cc.cell_row),
                author=author,
                text=text,
                runs=runs_tuple,
            ))
        return out

    @_serialized
    def data_validations(self, sheet_idx: int) -> list[DataValidation]:
        """Data validations on ``sheet_idx`` (dropdowns + numeric / date
        / time / text-length / custom). Empty list for sheets without a
        ``<dataValidations>`` block — and, on a :func:`open_lazy` book,
        for a sheet not yet loaded. Extended fields (``kind``, ``op``,
        ``formula1``, ``formula2``) require libzlsx 0.2.6+; on older
        libraries they fall back to the list-only defaults."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_READER_DV:
            raise RuntimeError(
                "loaded libzlsx does not expose data_validations "
                "(requires 0.2.5+); upgrade libzlsx"
            )
        count = _ffi.lib.zlsx_data_validation_count(self._handle, sheet_idx)
        out: list[DataValidation] = []
        dv = _ffi.CDataValidation()
        for i in range(count):
            rc = _ffi.lib.zlsx_data_validation_at(
                self._handle, sheet_idx, i, ctypes.byref(dv)
            )
            if rc != 0:
                continue
            vals: list[str] = []
            vptr = ctypes.POINTER(ctypes.c_ubyte)()
            vlen = ctypes.c_size_t(0)
            for vi in range(dv.values_count):
                vrc = _ffi.lib.zlsx_data_validation_value_at(
                    self._handle, sheet_idx, i, vi,
                    ctypes.byref(vptr), ctypes.byref(vlen),
                )
                if vrc != 0:
                    continue
                vals.append(
                    ctypes.string_at(vptr, vlen.value).decode("utf-8", errors="replace")
                )
            kind = "list"
            op: str | None = None
            f1 = ""
            f2 = ""
            if _ffi._HAS_READER_DV_EXT:
                kind_code = _ffi.lib.zlsx_data_validation_kind(
                    self._handle, sheet_idx, i
                )
                kind = _DV_KIND_FROM_CODE.get(kind_code, "unknown")
                op_code = _ffi.lib.zlsx_data_validation_operator(
                    self._handle, sheet_idx, i
                )
                op = _DV_OP_FROM_CODE.get(op_code)
                f1 = _read_dv_formula(
                    _ffi.lib.zlsx_data_validation_formula1,
                    self._handle, sheet_idx, i,
                )
                f2 = _read_dv_formula(
                    _ffi.lib.zlsx_data_validation_formula2,
                    self._handle, sheet_idx, i,
                )
            out.append(DataValidation(
                top_left=CellRef(col=dv.top_left_col, row=dv.top_left_row),
                bottom_right=CellRef(col=dv.bottom_right_col, row=dv.bottom_right_row),
                values=tuple(vals),
                kind=kind,
                op=op,
                formula1=f1,
                formula2=f2,
            ))
        return out

    @_serialized
    def shared_strings_count(self) -> int:
        """Total number of shared-string entries in the workbook.
        Returns 0 when the workbook has no ``xl/sharedStrings.xml``
        part (small xlsx files with only inline strings).

        Pair with :meth:`shared_string_at` + :meth:`rich_text` to
        enumerate every entry and discover which indices carry
        rich-text runs. Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_SST_ENUM:
            raise RuntimeError(
                "loaded libzlsx does not expose shared_strings_count "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        return _ffi.lib.zlsx_shared_string_count(self._handle)

    @_serialized
    def shared_string_at(self, sst_idx: int) -> str:
        """Return shared-string entry ``sst_idx`` as a decoded UTF-8
        ``str``. Raises :class:`IndexError` on out-of-range. On a
        :func:`open_sst_lazy` book the entry is decoded on its first
        touch and cached; a failure of that decode (a plain entry's
        malformed entity, which the eager openers refuse at open —
        ``MalformedXml`` — or its allocation) raises :class:`ZlsxError` named after the reader's
        error where the library reports it apart from the bound (libzlsx
        0.9.0+, ``zlsx_book_shared_string``; an older dylib folds every
        failure into ``IndexError``). Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        # ctypes masks an int past the C `size_t` (2**64 reads entry 0;
        # in-house r2 A-PY-206, pre-existing) — the bound is judged here.
        if not 0 <= sst_idx < (1 << 64):
            raise IndexError(f"sst_idx {sst_idx} out of range")
        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        if _ffi._HAS_LAZY_SST:
            rc = _ffi.lib.zlsx_book_shared_string(
                self._handle,
                sst_idx,
                ctypes.byref(out_ptr),
                ctypes.byref(out_len),
                self._err,
                _ERR_BUF_LEN,
            )
            if rc != _ffi.ZLSX_OK:
                name = _decode_err(self._err)
                if name == "SharedStringIndexOutOfRange":
                    raise IndexError(f"sst_idx {sst_idx} out of range")
                raise ZlsxError(f"zlsx_book_shared_string({sst_idx}): {name}")
        else:
            if not _ffi._HAS_SST_ENUM:
                raise RuntimeError(
                    "loaded libzlsx does not expose shared_string_at "
                    "(requires 0.2.6+); upgrade libzlsx"
                )
            rc = _ffi.lib.zlsx_shared_string_at(
                self._handle, sst_idx, ctypes.byref(out_ptr), ctypes.byref(out_len)
            )
            if rc != 0:
                raise IndexError(f"sst_idx {sst_idx} out of range")
        if out_len.value == 0:
            return ""
        return ctypes.string_at(out_ptr, out_len.value).decode("utf-8", errors="replace")

    def shared_strings(self) -> list[str]:
        """Materialise every shared-string entry into a Python list.
        Each element is the entry's plain-text form (rich-text runs
        are concatenated into the same string by the parser — pair
        with :meth:`rich_text` to get formatting back).

        Prefer :meth:`shared_string_at` + :meth:`shared_strings_count`
        when iterating a large SST to avoid materialising the full
        list. Requires libzlsx 0.2.6+."""
        count = self.shared_strings_count()
        return [self.shared_string_at(i) for i in range(count)]

    @_serialized
    def rich_text(self, sst_idx: int) -> list[RichRun] | None:
        """Rich-text runs for shared-string entry ``sst_idx``. Returns
        ``None`` for plain single-run strings (no ``<r>`` wrappers in
        the source XML — the common case, zero overhead). Returns a
        list of :class:`RichRun` for multi-run entries.

        SST indices can be discovered via iteration over cells: when a
        ``Cell`` is a string and you want to know if it was formatted,
        look up the corresponding SST index. Today that mapping isn't
        exposed — use this against arbitrary SST indices during
        exploration or when you've tracked the index yourself. A
        future iter will attach runs directly to string cells.

        Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_RICH_RUNS:
            raise RuntimeError(
                "loaded libzlsx does not expose rich_text "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        count = _ffi.lib.zlsx_rich_run_count(self._handle, sst_idx)
        if count == 0:
            return None
        out: list[RichRun] = []
        text_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        text_len = ctypes.c_size_t(0)
        bold = ctypes.c_uint8(0)
        italic = ctypes.c_uint8(0)
        color = ctypes.c_uint32(0)
        size = ctypes.c_float(0.0)
        font_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        font_len = ctypes.c_size_t(0)
        for i in range(count):
            rc = _ffi.lib.zlsx_rich_run_at(
                self._handle, sst_idx, i,
                ctypes.byref(text_ptr),
                ctypes.byref(text_len),
                ctypes.byref(bold),
                ctypes.byref(italic),
            )
            if rc != 0:
                continue
            color_val: int | None = None
            size_val: float | None = None
            font_val = ""
            if _ffi._HAS_RICH_RUNS_EXT:
                crc = _ffi.lib.zlsx_rich_run_color(
                    self._handle, sst_idx, i, ctypes.byref(color)
                )
                if crc == 0:
                    color_val = int(color.value)
                src = _ffi.lib.zlsx_rich_run_size(
                    self._handle, sst_idx, i, ctypes.byref(size)
                )
                if src == 0:
                    size_val = float(size.value)
                frc = _ffi.lib.zlsx_rich_run_font_name(
                    self._handle, sst_idx, i,
                    ctypes.byref(font_ptr), ctypes.byref(font_len),
                )
                if frc == 0 and font_len.value > 0:
                    font_val = ctypes.string_at(
                        font_ptr, font_len.value
                    ).decode("utf-8", errors="replace")
            out.append(RichRun(
                text=ctypes.string_at(text_ptr, text_len.value).decode("utf-8", errors="replace"),
                bold=bool(bold.value),
                italic=bool(italic.value),
                color_argb=color_val,
                size=size_val,
                font_name=font_val,
            ))
        return out

    @_serialized
    def number_format(self, style_idx: int) -> str | None:
        """Resolve a cell's style index (from ``Rows.style_indices()``)
        to its number-format code. Returns ``None`` on out-of-range
        indices or when the workbook has no ``xl/styles.xml``. Custom
        codes are whatever the source file declared; built-in ids
        decode to their canonical patterns (e.g. ``14`` →
        ``"m/d/yyyy"``). Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_NUM_FMT:
            raise RuntimeError(
                "loaded libzlsx does not expose number_format "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        rc = _ffi.lib.zlsx_number_format(
            self._handle, style_idx, ctypes.byref(out_ptr), ctypes.byref(out_len)
        )
        if rc != 0:
            return None
        return ctypes.string_at(out_ptr, out_len.value).decode("utf-8", errors="replace")

    @_serialized
    def cell_font(self, style_idx: int) -> Font | None:
        """Resolve a cell's style index to its :class:`Font` properties
        (bold / italic / color / size / name). Returns ``None`` on
        out-of-range indices or workbooks without ``xl/styles.xml``.
        Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_CELL_FONT:
            raise RuntimeError(
                "loaded libzlsx does not expose cell_font "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        cf = _ffi.CCellFont()
        rc = _ffi.lib.zlsx_cell_font(self._handle, style_idx, ctypes.byref(cf))
        if rc != 0:
            return None
        name = ""
        if cf.name_len > 0:
            name = ctypes.string_at(cf.name_ptr, cf.name_len).decode(
                "utf-8", errors="replace"
            )
        return Font(
            bold=bool(cf.bold),
            italic=bool(cf.italic),
            color_argb=int(cf.color_argb) if cf.has_color else None,
            size=float(cf.size) if cf.has_size else None,
            name=name,
        )

    @_serialized
    def cell_fill(self, style_idx: int) -> Fill | None:
        """Resolve a cell's style index to its :class:`Fill`
        (pattern + fg/bg ARGB). Returns ``None`` on out-of-range
        indices or workbooks without ``xl/styles.xml``. An all-defaults
        fill (``pattern="none"``, no colors) is still a non-None
        return. Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_CELL_FILL:
            raise RuntimeError(
                "loaded libzlsx does not expose cell_fill "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        cf = _ffi.CCellFill()
        rc = _ffi.lib.zlsx_cell_fill(self._handle, style_idx, ctypes.byref(cf))
        if rc != 0:
            return None
        pattern = "none"
        if cf.pattern_len > 0:
            pattern = ctypes.string_at(cf.pattern_ptr, cf.pattern_len).decode(
                "utf-8", errors="replace"
            )
        return Fill(
            pattern=pattern,
            fg_color_argb=int(cf.fg_color_argb) if cf.has_fg else None,
            bg_color_argb=int(cf.bg_color_argb) if cf.has_bg else None,
        )

    @_serialized
    def cell_border(self, style_idx: int) -> Border | None:
        """Resolve a cell's style index to its :class:`Border`
        (left/right/top/bottom/diagonal sides). Returns ``None`` on
        out-of-range indices or workbooks without ``xl/styles.xml``.
        Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_CELL_BORDER:
            raise RuntimeError(
                "loaded libzlsx does not expose cell_border "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        cb = _ffi.CCellBorder()
        rc = _ffi.lib.zlsx_cell_border(self._handle, style_idx, ctypes.byref(cb))
        if rc != 0:
            return None

        def _side(s: _ffi.CBorderSide) -> BorderSide:
            style = ""
            if s.style_len > 0:
                style = ctypes.string_at(s.style_ptr, s.style_len).decode(
                    "utf-8", errors="replace"
                )
            return BorderSide(
                style=style,
                color_argb=int(s.color_argb) if s.has_color else None,
            )

        return Border(
            left=_side(cb.left),
            right=_side(cb.right),
            top=_side(cb.top),
            bottom=_side(cb.bottom),
            diagonal=_side(cb.diagonal),
        )

    @_serialized
    def cell_alignment(self, style_idx: int) -> Alignment | None:
        """Resolve a cell's style index to its :class:`Alignment`
        (horizontal + wrap_text). Returns ``None`` on out-of-range
        indices. Cells without a nested ``<alignment>`` child surface
        as ``Alignment(horizontal="", wrap_text=False)`` — the OOXML
        default that the writer omits."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_CELL_ALIGNMENT:
            raise RuntimeError(
                "loaded libzlsx does not expose cell_alignment "
                "(requires post-0.3.0 libzlsx); upgrade libzlsx"
            )
        # Bound-check before ctypes narrows to c_uint32. A Python int
        # outside [0, UINT32_MAX] would silently wrap and return
        # metadata for the wrong style; mirror the C ABI's "out of
        # range → None" contract.
        if style_idx < 0 or style_idx > 0xFFFFFFFF:
            return None
        ca = _ffi.CellAlignment()
        rc = _ffi.lib.zlsx_cell_alignment(self._handle, style_idx, ctypes.byref(ca))
        if rc != 0:
            return None
        horizontal = ""
        if ca.horizontal_len > 0:
            horizontal = ctypes.string_at(ca.horizontal_ptr, ca.horizontal_len).decode(
                "utf-8", errors="replace"
            )
        return Alignment(horizontal=horizontal, wrap_text=bool(ca.wrap_text))

    @_serialized
    def is_date_format(self, style_idx: int) -> bool:
        """True when the style index resolves to a date / time /
        datetime pattern. Combine with ``xlsx.fromExcelSerial`` (or
        the Python equivalent) to auto-convert numeric cells to
        datetimes. Requires libzlsx 0.2.6+."""
        if not self._handle:
            raise ZlsxError("book is closed")
        if not _ffi._HAS_NUM_FMT:
            raise RuntimeError(
                "loaded libzlsx does not expose is_date_format "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        return bool(_ffi.lib.zlsx_is_date_format(self._handle, style_idx))

    def close(self) -> None:
        """Drop our reference to the book. Active row iterators hold their
        own references, so this is safe to call before iteration finishes —
        the C ABI's refcount keeps the state alive until the last handle
        closes (a :func:`open_lazy` book's file with it). Taken under the
        book's lock, so a close racing any call on the book from another
        thread waits for it and every later call raises ``ZlsxError``
        (in-house r2 S3E1-REL-201 / THR-201, r3 THR-301 / -302: the C
        header forbids a concurrent close, and the shipped shape freed the
        state under a getter)."""
        # A `Book.__new__` instance whose open failed is discarded before
        # `_attach` ran: `__del__` reaches here with no lock and no handle.
        lock = getattr(self, "_lock", None)
        if lock is None:
            return
        with lock:
            if self._handle:
                _ffi.lib.zlsx_book_close(self._handle)
                self._handle = None

    def __enter__(self) -> "Book":
        return self

    def __exit__(self, *exc_info) -> None:
        self.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            # __del__ must not raise.
            pass


# ─── Sheet ────────────────────────────────────────────────────────────


class Sheet:
    """A single worksheet within a :class:`Book`. Construct via
    :meth:`Book.sheet`."""

    def __init__(self, book: Book, index: int):
        self._book = book
        self.index = index
        self.name = book.sheets[index]

    @property
    def state(self) -> str:
        """This sheet's visibility — :meth:`Book.sheet_state` for
        :attr:`index` (``"visible"`` / ``"hidden"`` / ``"veryHidden"``).
        Requires libzlsx 0.9.0+."""
        return self._book.sheet_state(self.index)

    def rows(self) -> "Rows":
        """Return a row iterator. Each iteration yields a ``list`` whose
        elements are Python values (see module docstring for the type
        mapping)."""
        if not self._book._handle:
            raise ZlsxError("Book is closed")
        return Rows(self._book, self.index)

    def read_all(self, header: bool = False) -> "tuple[list | None, list[list]]":
        """Materialise every row in this sheet into a ``list[list]``.

        Returns ``(header_row, data_rows)``. When ``header=True`` the
        first row is split out as the header; otherwise ``header_row``
        is ``None`` and ``data_rows`` contains every row.

        Convenience wrapper for callers who want to feed the result
        into ``pandas.DataFrame`` or ``polars.DataFrame``:

        .. code-block:: python

            with zlsx.open("data.xlsx") as book:
                headers, rows = book.sheet(0).read_all(header=True)
            df = pandas.DataFrame(rows, columns=headers)

        No optional dependency on pandas/polars — the return shape is
        plain Python lists, so any tabular library can consume it.

        Uses the bulk-FFI ``zlsx_matrix_open`` path when libzlsx 0.2.8+
        is loaded — one FFI call drains every row into a packed buffer,
        avoiding per-row dispatch overhead. Falls back to the per-row
        iterator on older libraries; result is identical."""
        if not self._book._handle:
            raise ZlsxError("Book is closed")
        if not _ffi._HAS_MATRIX:
            with self.rows() as r:
                all_rows = list(r)
            if not header or len(all_rows) == 0:
                return (None, all_rows)
            return (all_rows[0], all_rows[1:])

        err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        with self._book._lock:
            # The closed check belongs under the lock: a close that won it
            # between the courtesy check above and here nulled the handle
            # (in-house r3 S3E1-THR-301 — the legacy opener took NULL).
            if not self._book._handle:
                raise ZlsxError("Book is closed")
            handle = _ffi.lib.zlsx_matrix_open(
                self._book._handle, self.index, err, _ERR_BUF_LEN
            )
        if not handle:
            raise ZlsxError(f"zlsx_matrix_open: {_decode_err(err)}")
        try:
            cells_ptr = _ffi.cell_ptr()
            offsets_ptr = ctypes.POINTER(ctypes.c_size_t)()
            n_rows = ctypes.c_size_t()
            _ffi.lib.zlsx_matrix_data(
                handle,
                ctypes.byref(cells_ptr),
                ctypes.byref(offsets_ptr),
                ctypes.byref(n_rows),
            )
            n = n_rows.value
            all_rows = [None] * n
            # Inline cell decoding into the hot loop — saves the
            # Python function-call overhead × cell-count. On ECDC
            # (~441k cells) that's measurable.
            CE = _ffi.CELL_EMPTY
            CS = _ffi.CELL_STRING
            CI = _ffi.CELL_INTEGER
            CN = _ffi.CELL_NUMBER
            CB = _ffi.CELL_BOOLEAN
            string_at = ctypes.string_at
            for r_idx in range(n):
                start = offsets_ptr[r_idx]
                end = offsets_ptr[r_idx + 1]
                row = [None] * (end - start)
                ridx = 0
                for c in range(start, end):
                    cell = cells_ptr[c]
                    tag = cell.tag
                    if tag == CE:
                        v = None
                    elif tag == CS:
                        slen = cell.str_len
                        v = "" if slen == 0 else string_at(cell.str_ptr, slen).decode("utf-8", "replace")
                    elif tag == CI:
                        v = cell.i
                    elif tag == CN:
                        v = cell.f
                    elif tag == CB:
                        v = bool(cell.b)
                    else:
                        v = None
                    row[ridx] = v
                    ridx += 1
                all_rows[r_idx] = row
        finally:
            _ffi.lib.zlsx_matrix_close(handle)

        if not header or n == 0:
            return (None, all_rows)
        return (all_rows[0], all_rows[1:])


# ─── Rows ─────────────────────────────────────────────────────────────


#: The context a `Rows` over an eager book enters per row — one shared
#: instance, so the unlocked path pays no allocation (in-house r1
#: A-PERF-103 / B-PY-101).
_NO_LOCK = contextlib.nullcontext()


class Rows:
    """Iterator over a sheet's rows. Normally constructed via
    :meth:`Sheet.rows`.

    The returned row lists are built fresh on each iteration — the
    underlying string slices point into library-owned buffers that are
    only valid until the next call, and we decode them to Python ``str``
    immediately to avoid dangling references.
    """

    def __init__(self, book: Book, sheet_idx: int, *, _handle=None):
        self._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        # Hold a reference to the Python Book so callers using iter29
        # helpers (`style_indices`, `number_format`) don't have to
        # thread it themselves, and to extend GC lifetime of the
        # underlying Book handle until this iterator is closed.
        self._book = book
        self._current_len = 0
        # On a book whose shared strings decode on first touch, a row's
        # read — `next()`, and `skip()`, which the library drains through
        # `next()` on a sheet with shared or array formulas — mutates
        # the handle (the resolution cache and its arena), so two
        # iterators on two threads over one such book race without the
        # book's lock (in-house r1 THR-101, both reviewers, reproduced
        # on `skip`); a Rows over every other book reads loaded state
        # and stays unlocked (one iterator per thread). The lock
        # outlives a close, as the iterator does.
        self._row_ctx = book._lock if book.sst_lazy else _NO_LOCK
        if _handle is not None:
            # `Book.stream_sheet` opened the handle through the status
            # export; adopt it (the C handle already retains the book).
            self._handle = _handle
            return
        # The legacy opener loads the sheet on demand on a lazy book —
        # under the book's lock, like every other call on the book, and
        # the closed check under it too: `Sheet.rows`'s check is a
        # courtesy, a close that won the lock in between nulled the handle
        # (in-house r3 S3E1-THR-301), and the public constructor had none.
        self._handle = None
        with book._lock:
            if not book._handle:
                raise ZlsxError("Book is closed")
            self._handle = _ffi.lib.zlsx_rows_open(
                book._handle, sheet_idx, self._err, _ERR_BUF_LEN
            )
        if not self._handle:
            raise ZlsxError(f"zlsx_rows_open: {_decode_err(self._err)}")

    def __iter__(self) -> Iterator[list]:
        return self

    def __next__(self) -> list:
        if not self._handle:
            raise ZlsxError("Rows iterator is closed")
        cells_ptr = _ffi.cell_ptr()
        cells_len = ctypes.c_size_t()
        with self._row_ctx:
            rc = _ffi.lib.zlsx_rows_next(
                self._handle,
                ctypes.byref(cells_ptr),
                ctypes.byref(cells_len),
                self._err,
                _ERR_BUF_LEN,
            )
        if rc <= 0:
            # No current row any more — the side-channel accessors
            # (`style_indices`, `formula_strings`, …) answer for the
            # row the last successful `next()` yielded, and only that.
            self._current_len = 0
        if rc == 0:
            raise StopIteration
        if rc < 0:
            raise ZlsxError(f"zlsx_rows_next: {_decode_err(self._err)}")

        self._current_len = cells_len.value
        row = [_cell_to_py(cells_ptr[i]) for i in range(cells_len.value)]
        return row

    def style_indices(self) -> list[int | None]:
        """Style index for each cell in the most recently yielded row.
        ``None`` when the source `<c>` had no ``s`` attribute (General
        format). Layout mirrors the last row returned by ``next()`` so
        positional indexing matches; ``[]`` before the first row, after
        a ``skip(n)`` with ``n >= 1`` (``skip(0)`` is a no-op) and once
        ``next()`` has raised (there is no current row then). Raises
        :class:`RuntimeError` if the loaded libzlsx predates the 0.2.6+
        numFmt ABI."""
        if not self._handle:
            raise ZlsxError("Rows iterator is closed")
        if not _ffi._HAS_NUM_FMT:
            raise RuntimeError(
                "loaded libzlsx does not expose per-cell style indices "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        out: list[int | None] = []
        sidx = ctypes.c_uint32(0)
        for col in range(self._current_len):
            rc = _ffi.lib.zlsx_rows_style_at(self._handle, col, ctypes.byref(sidx))
            if rc == 0:
                out.append(int(sidx.value))
            elif rc == 1:
                out.append(None)
            else:
                # Out of range shouldn't happen within _current_len.
                out.append(None)
        return out

    # ── S3b slice 11: the formula / error side channels ──────────────
    #
    # The reader keeps them beside the cells so the value list never
    # changed shape: a formula cell's element is its cached value and
    # an error cell's is the literal string. Each accessor mirrors
    # `style_indices` — one list aligned to the last row `next()`
    # yielded, empty before the first row, after a `skip(n)` with
    # `n >= 1` and once `next()` has raised.

    def _require_rows_formulas(self) -> None:
        if not self._handle:
            raise ZlsxError("Rows iterator is closed")
        if not _ffi._HAS_ROWS_FORMULAS:
            raise RuntimeError(
                "loaded libzlsx does not expose the row formula / error "
                "side channels (requires 0.9.0+); upgrade libzlsx"
            )

    def formula_strings(self) -> list[str | None]:
        """Own formula text for each cell of the most recently yielded
        row — the ``<f>`` body with XML entities decoded — for a
        stand-alone formula, a shared-formula base or an array-formula
        base; ``None`` for a value cell, an error cell, or a shared /
        array slave (see :meth:`formula_refs`). The row's element at
        the same index is the cached value (``None`` for a formula-only
        cell). The ``formula`` field of ``zlsx cells``' ``t:"formula"``
        records. Requires libzlsx 0.9.0+."""
        self._require_rows_formulas()
        out: list[str | None] = []
        ptr = ctypes.POINTER(ctypes.c_ubyte)()
        length = ctypes.c_size_t()
        for col in range(self._current_len):
            rc = _ffi.lib.zlsx_rows_formula_at(
                self._handle, col, ctypes.byref(ptr), ctypes.byref(length)
            )
            if rc == 0:
                out.append(
                    ""
                    if length.value == 0
                    else ctypes.string_at(ptr, length.value).decode("utf-8", errors="replace")
                )
            else:
                out.append(None)
        return out

    def formula_refs(self) -> list[CellRef | None]:
        """Base cell of each shared- or array-formula slave in the most
        recently yielded row — a cell with no ``<f>`` body of its own
        whose formula is the base's text — as a :class:`CellRef`
        (``col`` 0-based, ``row`` 1-based); ``None`` elsewhere. Exactly
        one of :meth:`formula_strings` and this is set for a formula
        cell. The ``formula_ref`` field of ``zlsx cells``' ``t:"formula"``
        records (as A1 there). Requires libzlsx 0.9.0+."""
        self._require_rows_formulas()
        out: list[CellRef | None] = []
        col_out = ctypes.c_uint32(0)
        row_out = ctypes.c_uint32(0)
        for col in range(self._current_len):
            rc = _ffi.lib.zlsx_rows_formula_ref_at(
                self._handle, col, ctypes.byref(col_out), ctypes.byref(row_out)
            )
            out.append(CellRef(int(col_out.value), int(row_out.value)) if rc == 0 else None)
        return out

    def error_strings(self) -> list[str | None]:
        """The Excel error literal (``"#DIV/0!"``, ``"#N/A"``, ``"#REF!"``,
        ``"#VALUE!"``, ``"#NUM!"``, ``"#NAME?"``, ``"#NULL!"``,
        ``"#GETTING_DATA"``) for each ``t="e"`` cell of the most
        recently yielded row; ``None`` elsewhere — including a formula
        cell whose cached value is an error, where the formula wins.
        The row's element at the same index is the same literal as a
        plain ``str``. The ``v`` of ``zlsx cells``' ``t:"error"``
        records. Requires libzlsx 0.9.0+."""
        self._require_rows_formulas()
        out: list[str | None] = []
        ptr = ctypes.POINTER(ctypes.c_ubyte)()
        length = ctypes.c_size_t()
        for col in range(self._current_len):
            rc = _ffi.lib.zlsx_rows_error_at(
                self._handle, col, ctypes.byref(ptr), ctypes.byref(length)
            )
            if rc == 0:
                out.append(
                    ""
                    if length.value == 0
                    else ctypes.string_at(ptr, length.value).decode("utf-8", errors="replace")
                )
            else:
                out.append(None)
        return out

    def skip(self, n: int) -> int:
        """Advance past ``n`` rows without decoding their cells; returns
        how many were actually skipped (fewer than ``n`` only at end of
        sheet).

        Equivalent to calling ``next()`` ``n`` times and throwing the
        results away — same landing row, same numbering — but it does
        not build the Python row lists for what it passes. That makes
        range-partitioned reads affordable: partition *i* of a sheet
        must first get past *i·size* rows it will never look at, so
        decoding them turns K partitions into O(K²) work.

        Falls back to draining ``next()`` against a pre-0.8.0 libzlsx,
        so callers need no version check of their own.

        Afterwards there is no current row: the side-channel accessors
        (``style_indices``, ``parse_date``, ``formula_strings``, …)
        answer ``[]`` / ``None`` until the next ``next()``. A
        ``skip(0)`` is a no-op and keeps the row.
        """
        if n < 0:
            raise ValueError(f"skip count must be non-negative, got {n}")
        if not self._handle:
            raise ZlsxError("Rows iterator is closed")
        if n == 0:
            return 0

        if not _ffi._HAS_ROWS_SKIP:
            skipped = 0
            for _ in range(n):
                try:
                    next(self)
                except StopIteration:
                    break
                skipped += 1
            # The drained rows were never yielded to the caller: no
            # current row, as on the library path (in-house r2
            # S3B-REL-202).
            self._current_len = 0
            return skipped

        out = ctypes.c_size_t(0)
        with self._row_ctx:
            rc = _ffi.lib.zlsx_rows_skip(
                self._handle, n, ctypes.byref(out), self._err, _ERR_BUF_LEN
            )
        # The previous row's cells are gone whether or not the skip
        # landed (the library empties its view before it reads); keep
        # the side-channel accessors from answering for a row that is
        # no longer current — or, after a failure, for the torn one.
        self._current_len = 0
        if rc != 0:
            raise ZlsxError(f"zlsx_rows_skip: {_decode_err(self._err)}")
        return int(out.value)

    def parse_date(self, col_idx: int) -> "datetime.datetime | None":
        """Decode the current-row cell at ``col_idx`` as a date-styled
        number. Returns a Python ``datetime.datetime`` when the cell
        is a number/integer AND its style resolves to a date format
        AND the serial is in the valid Excel range (>= 61). Returns
        ``None`` otherwise (including out-of-range col_idx, string
        cells, and plain numbers without a date style).

        Rows only surface the current row — call after ``next()``.
        Requires libzlsx 0.2.6+."""
        import datetime as _dt
        if not self._handle:
            raise ZlsxError("Rows iterator is closed")
        if not _ffi._HAS_PARSE_DATE:
            raise RuntimeError(
                "loaded libzlsx does not expose rows_parse_date "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        # Bound on the current row here, before the index narrows to
        # c_size_t: the library answers for the row the last `next()`
        # yielded and nothing else, and a negative index would wrap.
        if col_idx < 0 or col_idx >= self._current_len:
            return None
        dt = _ffi.CDateTime()
        rc = _ffi.lib.zlsx_rows_parse_date(
            self._handle, col_idx, ctypes.byref(dt)
        )
        if rc != 0:
            return None
        return _dt.datetime(
            year=int(dt.year),
            month=int(dt.month),
            day=int(dt.day),
            hour=int(dt.hour),
            minute=int(dt.minute),
            second=int(dt.second),
        )

    def close(self) -> None:
        if self._handle:
            _ffi.lib.zlsx_rows_close(self._handle)
            self._handle = None

    def __enter__(self) -> "Rows":
        return self

    def __exit__(self, *exc_info) -> None:
        self.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            pass


# ─── Public entry point ───────────────────────────────────────────────


def to_excel_serial(dt) -> float:
    """Convert a Python ``datetime.datetime`` / ``datetime.date`` to
    an Excel serial-date number suitable for passing as a numeric
    cell. Combine with ``Style(number_format="yyyy-mm-dd")`` to
    write a date cell round-trippable via ``Rows.parse_date``.

    Raises ``ValueError`` when the date is outside the
    round-trippable range (year < 1900 or > 9999, or ≤ 1900-02-29 —
    the 1900 leap-year bug exclusion). Requires libzlsx 0.2.6+.
    """
    import datetime as _dt
    if not _ffi._HAS_TO_EXCEL_SERIAL:
        raise RuntimeError(
            "loaded libzlsx does not expose datetime_to_serial "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    # datetime.date (not datetime.datetime) has no hour/minute/second
    # — treat it as midnight.
    if isinstance(dt, _dt.datetime):
        h, m, s = dt.hour, dt.minute, dt.second
    elif isinstance(dt, _dt.date):
        h, m, s = 0, 0, 0
    else:
        raise TypeError(
            f"expected datetime.date or datetime.datetime, got {type(dt).__name__}"
        )
    cdt = _ffi.CDateTime(
        year=dt.year, month=dt.month, day=dt.day,
        hour=h, minute=m, second=s, _pad=0,
    )
    out = ctypes.c_double(0.0)
    rc = _ffi.lib.zlsx_datetime_to_serial(ctypes.byref(cdt), ctypes.byref(out))
    if rc != 0:
        raise ValueError(
            f"{dt!r} is outside Excel's round-trippable date range "
            "(year 1900..9999, > 1900-02-29)"
        )
    return float(out.value)


def open(path: Union[str, Path]) -> Book:  # noqa: A001  (shadows builtin by design)
    """Open an ``.xlsx`` file for reading.

    Returns a :class:`Book` handle. The file must exist and be a valid
    xlsx archive. Raises :class:`ZlsxError` on parse failure.
    """
    return Book(path)


def open_bytes(data: Union[bytes, bytearray, memoryview]) -> Book:
    """Open an ``.xlsx`` workbook from bytes already in memory.

    No filesystem access, no temp file: the buffer is parsed eagerly and
    borrowed only for the duration of this call — the caller may discard
    ``data`` immediately after ``open_bytes`` returns. This is the entry
    point for callers that receive workbook bytes without a path (SQL
    UDFs over binary columns, network payloads, object-store reads)::

        with zlsx.open_bytes(content) as book:
            for row in book.sheet(0).rows():
                ...

    Raises :class:`ZlsxError` on parse failure.
    """
    raw = bytes(data)
    book = Book.__new__(Book)
    book._handle = None
    book._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
    handle = _ffi.lib.zlsx_book_open_buffer(raw, len(raw), book._err, _ERR_BUF_LEN)
    if not handle:
        raise ZlsxError(f"zlsx_book_open_buffer({len(raw)} bytes): {_decode_err(book._err)}")
    book._attach(handle)
    return book


def open_lazy(path: Union[str, Path]) -> Book:
    """Open an ``.xlsx`` file lazily: the sheet inventory, the shared
    strings, the styles and the theme are read now; each sheet's XML and
    its side indices (merged ranges, hyperlinks, data validations,
    comments) are extracted on first touch — :meth:`Book.preload_sheet`,
    :meth:`Book.stream_sheet`, :meth:`Sheet.rows` or :meth:`Sheet.read_all`
    on that sheet. Until
    then :meth:`Book.merged_ranges` and its siblings answer for an
    unloaded sheet as for one that has none; the workbook-wide getters
    (:attr:`Book.sheets`, :meth:`Book.sheet_state`,
    :meth:`Book.shared_string_at`, the style lookups) are populated at
    open. The book reads as :attr:`Book.lazy`.

    The file stays open until the last handle closes (row iterators
    included), so on Windows it cannot be renamed or deleted meanwhile;
    :func:`open` loads every sheet and releases the file before
    returning, and is the opener for that case. On a workbook of many
    sheets where the caller reads one, the lazy open skips the other
    sheets' extraction entirely::

        with zlsx.open_lazy("wide.xlsx") as book:
            for row in book.stream_sheet("Q3"):
                ...

    Threads may share one book: the C library does not lock a handle (its
    same-handle rule is the caller's — a lazy handle's first touch of a
    sheet mutates it, and ctypes releases the GIL around every foreign
    call), so py-zlsx serialises every call on the book — the per-sheet
    loads and getters (:meth:`Book.preload_sheet`, :meth:`Book.stream_sheet`,
    :meth:`Sheet.rows`, :meth:`Sheet.read_all`, :meth:`Book.merged_ranges`
    and its siblings), the workbook-wide getters (:meth:`Book.sheet_state`,
    :meth:`Book.shared_string_at`, the style lookups), and
    :meth:`Book.close` — with a per-book lock, on lazy and eager books
    alike (a bulk read of one sheet therefore waits for another's on the
    same book; a close waits for the call in flight, and every later call
    raises :class:`ZlsxError`). Iterating a :class:`Rows` is unlocked: one
    iterator per thread, and it outlives a close through the C refcount
    (on a :func:`open_sst_lazy` book each row's read or skip takes the
    lock).

    Raises :class:`ZlsxError` on parse failure, named after the reader's
    error. Requires libzlsx 0.9.0+ (``zlsx_book_open_lazy``).
    """
    if not _ffi._HAS_LAZY_SHEETS:
        raise RuntimeError(
            "loaded libzlsx does not expose open_lazy (requires 0.9.0+); "
            "upgrade libzlsx"
        )
    book = Book.__new__(Book)
    book._handle = None
    book._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
    handle = _ffi.book_handle()
    rc = _ffi.lib.zlsx_book_open_lazy(
        str(path).encode("utf-8"), ctypes.byref(handle), book._err, _ERR_BUF_LEN
    )
    if rc != _ffi.ZLSX_OK:
        raise ZlsxError(f"zlsx_book_open_lazy({str(path)!r}): {_decode_err(book._err)}")
    book._attach(handle.value, lazy=True)
    return book


def open_sst_lazy(path: Union[str, Path]) -> Book:
    """Open an ``.xlsx`` file with the shared-string table indexed, not
    decoded: every sheet is loaded and the file released before this
    returns (:func:`open`'s shape), but each shared-string entry's text
    is decoded on first touch — :meth:`Book.shared_string_at`, or a row
    that resolves a cell to it — and cached for the book's lifetime, so
    a workbook of millions of unique strings costs the entries the
    caller reaches, not the table. Rich runs (:meth:`Book.rich_text`),
    styles, the sheet inventory and every per-sheet side index are
    populated at open as on every book. The book reads as
    :attr:`Book.sst_lazy`. A sparse read wins; a full sweep decodes
    every entry it meets and costs a little more than :func:`open`::

        with zlsx.open_sst_lazy("huge_sst.xlsx") as book:   # book.sst_lazy is True
            for row in book.sheet("Q3").rows():             # decodes the strings it yields
                ...

    The deferred decode removes no validation — neither opener refuses
    a torn entry (a ``<t>`` that never closes) — but the two read such a
    table differently: on :func:`open` the torn entry swallows markup
    and the entries after it up to the next ``</t>`` (every later index
    shifts), while this opener bounds each entry by its ``</si>``, keeps
    the ordinal and yields the text before the tear. What the deferral
    defers, for a plain entry, is the entity decode's verdict — a
    malformed entity that :func:`open` refuses at open (``MalformedXml``)
    fails here at the entry's first touch; a rich-text entry's runs are
    decoded at open here too, so its malformed entity refuses the open
    on both — and the allocation: :class:`ZlsxError` from
    :meth:`Book.shared_string_at` or the row iteration, named after the
    reader's error. Threads may share the book as they share any other
    (see :func:`open_lazy`), and here a :class:`Rows` takes the
    per-book lock for each row it yields or skips, since a first touch
    mutates the handle.

    Raises :class:`ZlsxError` on parse failure, named after the reader's
    error. Requires libzlsx 0.9.0+ (``zlsx_book_open_sst_lazy``).
    """
    if not _ffi._HAS_LAZY_SST:
        raise RuntimeError(
            "loaded libzlsx does not expose open_sst_lazy (requires 0.9.0+); "
            "upgrade libzlsx"
        )
    book = Book.__new__(Book)
    book._handle = None
    book._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
    handle = _ffi.book_handle()
    rc = _ffi.lib.zlsx_book_open_sst_lazy(
        str(path).encode("utf-8"), ctypes.byref(handle), book._err, _ERR_BUF_LEN
    )
    if rc != _ffi.ZLSX_OK:
        raise ZlsxError(f"zlsx_book_open_sst_lazy({str(path)!r}): {_decode_err(book._err)}")
    book._attach(handle.value, sst_lazy=True)
    return book


def read(
    path: Union[str, Path],
    sheet: Union[int, str] = 0,
    header: bool = False,
) -> "tuple[list | None, list[list]]":
    """Open ``path`` and materialise one sheet's rows in a single
    call. Closes the book before returning.

    ``sheet`` can be a 0-based index or a sheet name. ``header=True``
    splits the first row as the header; otherwise the entire sheet
    lands in the second element of the tuple.

    Wraps :meth:`Book.sheet` + :meth:`Sheet.read_all` for the
    "just-give-me-the-rows" case — typical entry point for callers
    that feed into pandas / polars:

    .. code-block:: python

        headers, rows = zlsx.read("data.xlsx", header=True)
        df = pandas.DataFrame(rows, columns=headers)
    """
    with open(path) as book:
        if isinstance(sheet, str):
            for i, name in enumerate(book.sheets):
                if name == sheet:
                    idx = i
                    break
            else:
                raise ZlsxError(f"sheet {sheet!r} not found; have {book.sheets!r}")
        else:
            idx = int(sheet)
            if idx < 0 or idx >= len(book.sheets):
                raise ZlsxError(
                    f"sheet index {idx} out of range (book has {len(book.sheets)} sheets)"
                )
        return book.sheet(idx).read_all(header=header)


# ─── Writer ───────────────────────────────────────────────────────────


def _py_value_to_cell(value):
    """Convert a Python value to a (ctypes Cell, optional keep-alive)
    tuple. For string cells, the keep-alive is the ctypes buffer holding
    the UTF-8 bytes — caller must hold it until the write call returns,
    otherwise cell.str_ptr becomes a dangling pointer."""
    cell = _ffi.Cell()
    if value is None:
        cell.tag = _ffi.CELL_EMPTY
        return cell, None
    if isinstance(value, bool):
        # Check bool BEFORE int — `isinstance(True, int)` is True in
        # Python, but we want True/False to emit as booleans.
        cell.tag = _ffi.CELL_BOOLEAN
        cell.b = 1 if value else 0
        return cell, None
    if isinstance(value, int):
        cell.tag = _ffi.CELL_INTEGER
        cell.i = value
        return cell, None
    if isinstance(value, float):
        cell.tag = _ffi.CELL_NUMBER
        cell.f = value
        return cell, None
    if isinstance(value, str):
        raw = value.encode("utf-8")
        cell.tag = _ffi.CELL_STRING
        cell.str_len = len(raw)
        # Create a ctypes array from the bytes and point str_ptr at it.
        # The bytes object + buffer must outlive the write call — we
        # return both so the caller holds the reference.
        buf = (ctypes.c_ubyte * len(raw)).from_buffer_copy(raw)
        cell.str_ptr = ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))
        return cell, buf
    raise TypeError(
        f"unsupported cell type: {type(value).__name__} (expected None, bool, int, float, str)"
    )


class SheetWriter:
    """A handle for writing rows to one sheet of a :class:`Writer`.

    Obtained via :meth:`Writer.add_sheet`. The underlying C handle is
    borrowed from the parent Writer and becomes invalid when the Writer
    is closed — do not hold on to a SheetWriter after its parent exits.
    """

    def __init__(self, parent: "Writer", handle):
        self._parent = parent
        self._handle = handle
        self._err = ctypes.create_string_buffer(_ERR_BUF_LEN)

    def _require_handle(self) -> None:
        """Raise a clear error if this SheetWriter was invalidated by
        ``Writer.close()``. Called at the top of every method that
        would otherwise pass a NULL pointer to the C ABI (whose
        signature is non-optional ``*SheetWriter`` and would null-deref
        on field access)."""
        if self._handle is None:
            raise RuntimeError(
                "SheetWriter used after its parent Writer was closed"
            )

    def write_row(self, values, styles=None) -> None:
        """Append a row. ``values`` is any iterable of ``None | bool |
        int | float | str``. Integers outside ±2^53-significant-bits
        raise :class:`ZlsxError` (Excel stores numerics as IEEE-754
        doubles — oversized ints would silently round on open).

        ``styles``, if provided, must be an iterable of the same length
        as ``values`` where each element is a style index returned by
        :meth:`Writer.add_style` (or 0 for the default no-style). If
        ``styles`` is None, every cell inherits the default formatting.
        """
        self._require_handle()
        cells_list = list(values)
        n = len(cells_list)

        if styles is not None:
            styles_list = list(styles)
            if len(styles_list) != n:
                raise ValueError(
                    f"styles length {len(styles_list)} must match values length {n}"
                )
        else:
            styles_list = None

        if n == 0:
            # Emit an empty row via the ABI's explicit null/zero path.
            rc = _ffi.lib.zlsx_sheet_writer_write_row(
                self._handle, None, 0, self._err, _ERR_BUF_LEN
            )
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row (empty): {_decode_err(self._err)}"
                )
            return

        cell_array = (_ffi.Cell * n)()
        # Hold str buffers alive for the duration of the C call — the
        # cell's str_ptr points into these buffers and ctypes won't
        # keep them alive on its own.
        keepers = []
        for i, v in enumerate(cells_list):
            cell, keeper = _py_value_to_cell(v)
            cell_array[i] = cell
            if keeper is not None:
                keepers.append(keeper)

        if styles_list is None:
            rc = _ffi.lib.zlsx_sheet_writer_write_row(
                self._handle,
                ctypes.cast(cell_array, _ffi.cell_ptr),
                n,
                self._err,
                _ERR_BUF_LEN,
            )
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row: {_decode_err(self._err)}"
                )
        else:
            if not _ffi._HAS_STYLES:
                raise RuntimeError(
                    "loaded libzlsx does not expose zlsx_sheet_writer_write_row_styled "
                    "(requires 0.2.4+); upgrade libzlsx or unset the styles argument"
                )
            style_array = (ctypes.c_uint32 * n)(*[int(s) for s in styles_list])
            rc = _ffi.lib.zlsx_sheet_writer_write_row_styled(
                self._handle,
                ctypes.cast(cell_array, _ffi.cell_ptr),
                style_array,
                n,
                self._err,
                _ERR_BUF_LEN,
            )
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row_styled: {_decode_err(self._err)}"
                )

        # Reference `keepers` past the call so ctypes doesn't free the
        # backing str buffers while the C side is still reading them.
        del keepers

    def write_row_with_formulas(self, values, formulas, dialect=None) -> None:
        """Append a row mixing plain value cells with formula cells.

        ``values`` is the same iterable accepted by :meth:`write_row` —
        for formula cells it carries the cached ``<v>`` value Excel
        shows until the sheet is recalculated (pass ``None`` for "no
        cached value").

        ``formulas`` must be an iterable of the same length: each
        element is ``None`` (regular value cell), a ``str`` with the
        formula text (e.g. ``"A1+B1"``, no leading ``=``), or a
        :class:`FormulaSpec` (M9a2) carrying a dialect —
        ``FormulaSpec.cse(text, ref)`` declares a legacy CSE rectangle
        anchored at that cell; its members (the range's other cells,
        written by later calls) carry cached values and no formula,
        and the save refuses while any rectangle is incomplete.

        ``dialect=`` is row-wide sugar applying one dialect to every
        plain-``str`` formula in the row (``"cse"`` is per-cell only —
        it needs a ref). Plain-``str`` rows keep the legacy ABI path,
        so they still work against an older dylib; FormulaSpec or
        ``dialect=`` requires libzlsx 0.8.0+.

        Requires libzlsx 0.2.7+. Raises :class:`RuntimeError` against
        an older dylib that doesn't ship the symbol.
        """
        self._require_handle()
        if not _ffi._HAS_WRITE_ROW_WITH_FORMULAS:
            raise RuntimeError(
                "loaded libzlsx does not expose write_row_with_formulas "
                "(requires 0.2.7+); upgrade libzlsx"
            )

        values_list = list(values)
        formulas_list = list(formulas)
        n = len(values_list)
        if len(formulas_list) != n:
            raise ValueError(
                f"formulas length {len(formulas_list)} must match values length {n}"
            )

        needs_v2 = dialect is not None or any(
            isinstance(f, FormulaSpec) for f in formulas_list
        )
        if needs_v2:
            return self._write_row_with_formulas_v2(values_list, formulas_list, dialect)

        if n == 0:
            rc = _ffi.lib.zlsx_sheet_writer_write_row_with_formulas(
                self._handle, None, None, None, 0, self._err, _ERR_BUF_LEN
            )
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row_with_formulas (empty): {_decode_err(self._err)}"
                )
            return

        cell_array = (_ffi.Cell * n)()
        formula_ptr_array = (ctypes.POINTER(ctypes.c_ubyte) * n)()
        formula_len_array = (ctypes.c_size_t * n)()
        # Hold all str buffers (cells + formulas) alive across the C call.
        keepers = []
        for i, v in enumerate(values_list):
            cell, keeper = _py_value_to_cell(v)
            cell_array[i] = cell
            if keeper is not None:
                keepers.append(keeper)

            f = formulas_list[i]
            if f is None:
                formula_ptr_array[i] = ctypes.cast(None, ctypes.POINTER(ctypes.c_ubyte))
                formula_len_array[i] = 0
            else:
                if not isinstance(f, str):
                    raise TypeError(
                        f"formulas[{i}] must be None or str, got {type(f).__name__}"
                    )
                if f == "":
                    # Empty string would round-trip to formula_len == 0,
                    # which the C ABI reads as "no formula on this column"
                    # — silently dropping the caller's intent. Reject up
                    # front instead. Pass None for "regular value cell".
                    raise ValueError(
                        f"formulas[{i}] is the empty string; pass None for a "
                        "regular value cell or a non-empty formula like 'A1+B1'"
                    )
                fbytes = f.encode("utf-8")
                # ctypes.c_char_p keeps `fbytes` referenced; cast to ubyte*
                # for the pointer array's element type.
                buf = ctypes.create_string_buffer(fbytes, len(fbytes))
                keepers.append(buf)
                formula_ptr_array[i] = ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))
                formula_len_array[i] = len(fbytes)

        rc = _ffi.lib.zlsx_sheet_writer_write_row_with_formulas(
            self._handle,
            ctypes.cast(cell_array, _ffi.cell_ptr),
            formula_ptr_array,
            formula_len_array,
            n,
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(
                f"zlsx_sheet_writer_write_row_with_formulas: {_decode_err(self._err)}"
            )

        # Keep the buffers alive until after the C call returns.
        del keepers

    def _write_row_with_formulas_v2(self, values_list, formulas_list, dialect) -> None:
        """The M9a2 descriptor path: per-cell zlsx_formula_cell_v1
        marshalling for FormulaSpec rows and the row-wide ``dialect=``
        sugar."""
        if not _ffi._HAS_FORMULAS_V2:
            raise RuntimeError(
                "loaded libzlsx does not expose write_row_with_formulas_v2 "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        if dialect is not None:
            if dialect not in ("scalar", "dynamic_array"):
                raise ValueError(
                    "row-wide dialect must be 'scalar' or 'dynamic_array'; "
                    "'cse' needs a per-cell ref — use FormulaSpec.cse(text, ref)"
                )

        n = len(values_list)
        if n == 0:
            rc = _ffi.lib.zlsx_sheet_writer_write_row_with_formulas_v2(
                self._handle, None, None, 0, self._err, _ERR_BUF_LEN
            )
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row_with_formulas_v2 (empty): "
                    f"{_decode_err(self._err)}"
                )
            return

        cell_array = (_ffi.Cell * n)()
        desc_array = (_ffi.FormulaCellV1 * n)()
        keepers = []
        for i, v in enumerate(values_list):
            cell, keeper = _py_value_to_cell(v)
            cell_array[i] = cell
            if keeper is not None:
                keepers.append(keeper)

            f = formulas_list[i]
            if f is None:
                continue  # ctypes zero-init: text NULL = plain slot
            if isinstance(f, str):
                if f == "":
                    raise ValueError(
                        f"formulas[{i}] is the empty string; pass None for a "
                        "regular value cell or a non-empty formula like 'A1+B1'"
                    )
                f = FormulaSpec(f, dialect or "scalar")
            elif not isinstance(f, FormulaSpec):
                raise TypeError(
                    f"formulas[{i}] must be None, str or FormulaSpec, "
                    f"got {type(f).__name__}"
                )
            tbytes = f.text.encode("utf-8")
            tbuf = ctypes.create_string_buffer(tbytes, len(tbytes))
            keepers.append(tbuf)
            desc_array[i].text = ctypes.cast(tbuf, ctypes.POINTER(ctypes.c_ubyte))
            desc_array[i].text_len = len(tbytes)
            desc_array[i].dialect = _FORMULA_DIALECT_CODES[f.dialect]
            if f.ref is not None:
                rbytes = f.ref.encode("utf-8")
                rbuf = ctypes.create_string_buffer(rbytes, len(rbytes))
                keepers.append(rbuf)
                desc_array[i].ref = ctypes.cast(rbuf, ctypes.POINTER(ctypes.c_ubyte))
                desc_array[i].ref_len = len(rbytes)

        rc = _ffi.lib.zlsx_sheet_writer_write_row_with_formulas_v2(
            self._handle,
            ctypes.cast(cell_array, _ffi.cell_ptr),
            desc_array,
            n,
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != _ffi.ZLSX_OK:
            raise ZlsxError(
                f"zlsx_sheet_writer_write_row_with_formulas_v2: "
                f"{_decode_err(self._err)}"
            )
        del keepers

    def write_rich_row(self, values) -> None:
        """Append a row mixing plain cells with rich-text cells.

        Each element of ``values`` is either a plain Python value
        (``None``, ``bool``, ``int``, ``float``, ``str``) or an
        iterable of :class:`RichRun` for a rich-text cell. Rich
        cells get emitted as a single ``<si>`` containing one
        ``<r><rPr/>…<t/></r>`` per run; plain cells follow the same
        semantics as :meth:`write_row`.

        Requires libzlsx 0.2.6+."""
        self._require_handle()
        if not _ffi._HAS_WRITE_RICH_ROW:
            raise RuntimeError(
                "loaded libzlsx does not expose write_rich_row "
                "(requires 0.2.6+); upgrade libzlsx"
            )
        cells_list = list(values)
        n = len(cells_list)
        if n == 0:
            rc = _ffi.lib.zlsx_sheet_writer_write_row(
                self._handle, None, 0, self._err, _ERR_BUF_LEN
            )
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_sheet_writer_write_row (empty): {_decode_err(self._err)}"
                )
            return

        cell_array = (_ffi.Cell * n)()
        lens_array = (ctypes.c_size_t * n)()
        ptrs_array = (ctypes.POINTER(_ffi.CRichRun) * n)()
        keepers: list = []

        for i, v in enumerate(cells_list):
            # A rich cell is any iterable of RichRun that isn't a str.
            if isinstance(v, (list, tuple)) and all(isinstance(r, RichRun) for r in v):
                runs_list = list(v)
                m = len(runs_list)
                if m == 0:
                    raise ValueError(
                        f"rich cell at column {i} has zero runs — pass a non-empty "
                        "list[RichRun] or use a plain value"
                    )
                run_array = (_ffi.CRichRun * m)()
                for j, r in enumerate(runs_list):
                    text_bytes = r.text.encode("utf-8")
                    text_buf = (ctypes.c_ubyte * max(len(text_bytes), 1)).from_buffer_copy(
                        text_bytes or b"\x00"
                    )
                    font_bytes = r.font_name.encode("utf-8") if r.font_name else b""
                    font_buf = (ctypes.c_ubyte * max(len(font_bytes), 1)).from_buffer_copy(
                        font_bytes or b"\x00"
                    )
                    run_array[j] = _ffi.CRichRun(
                        text_ptr=ctypes.cast(text_buf, ctypes.POINTER(ctypes.c_ubyte)),
                        text_len=len(text_bytes),
                        bold=1 if r.bold else 0,
                        italic=1 if r.italic else 0,
                        has_color=1 if r.color_argb is not None else 0,
                        has_size=1 if r.size is not None else 0,
                        color_argb=r.color_argb or 0,
                        size=r.size if r.size is not None else 0.0,
                        font_name_ptr=ctypes.cast(font_buf, ctypes.POINTER(ctypes.c_ubyte)),
                        font_name_len=len(font_bytes),
                    )
                    keepers.extend([text_buf, font_buf])
                # Placeholder plain cell — the C side ignores it when
                # rich_runs_lens[i] > 0.
                cell, keeper = _py_value_to_cell(None)
                cell_array[i] = cell
                if keeper is not None:
                    keepers.append(keeper)
                lens_array[i] = m
                ptrs_array[i] = ctypes.cast(run_array, ctypes.POINTER(_ffi.CRichRun))
                keepers.append(run_array)
            else:
                cell, keeper = _py_value_to_cell(v)
                cell_array[i] = cell
                if keeper is not None:
                    keepers.append(keeper)
                lens_array[i] = 0
                ptrs_array[i] = ctypes.POINTER(_ffi.CRichRun)()

        rc = _ffi.lib.zlsx_sheet_writer_write_rich_row(
            self._handle,
            ctypes.cast(cell_array, _ffi.cell_ptr),
            ptrs_array,
            lens_array,
            n,
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(
                f"zlsx_sheet_writer_write_rich_row: {_decode_err(self._err)}"
            )
        del keepers


# Attach the stage-5 per-sheet methods to SheetWriter.
# ------------------------------------------------------
# Implemented as module-level function attachments so the class body
# above stays focused on the stage 1-4 row-writing API.

def _sheet_set_column_width(self: "SheetWriter", col_idx: int, width: float) -> None:
    """Set the display width of column ``col_idx`` (0-based) in
    character units (Excel default 8.43). Validated upfront."""
    self._require_handle()
    if not _ffi._HAS_SHEET_FEATURES:
        raise RuntimeError(
            "loaded libzlsx does not expose sheet layout features "
            "(requires 0.2.4+); upgrade libzlsx"
        )
    # Bound-check signed Python ints before ctypes wraps them into
    # u32 — a bare `ctypes.c_uint32(-1)` becomes UINT32_MAX, which
    # then overflows `col_idx + 1` inside the Zig writer.
    if col_idx < 0:
        raise ValueError(f"col_idx must be >= 0, got {col_idx}")
    rc = _ffi.lib.zlsx_sheet_writer_set_column_width(
        self._handle, int(col_idx), float(width), self._err, _ERR_BUF_LEN
    )
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_set_column_width: {_decode_err(self._err)}"
        )


def _sheet_freeze_panes(self: "SheetWriter", rows: int = 0, cols: int = 0) -> None:
    """Freeze the top ``rows`` rows and left ``cols`` columns. Pass 0
    on an axis to leave it unfrozen. Overrides any previous freeze."""
    self._require_handle()
    if not _ffi._HAS_SHEET_FEATURES:
        raise RuntimeError(
            "loaded libzlsx does not expose freeze_panes (requires 0.2.4+); "
            "upgrade libzlsx"
        )
    if rows < 0 or cols < 0:
        raise ValueError(
            f"freeze_panes rows/cols must be >= 0, got rows={rows} cols={cols}"
        )
    _ffi.lib.zlsx_sheet_writer_freeze_panes(
        self._handle, int(rows), int(cols)
    )


def _sheet_set_row_height(self: "SheetWriter", row_idx: int, height: float) -> None:
    """Set the display height of row ``row_idx`` (0-based) in points.
    Excel accepts heights in (0, 409.5]. Raises :class:`ZlsxError`
    on ``InvalidRowHeight`` or ``RowOutOfRange``."""
    self._require_handle()
    if not _ffi._HAS_SET_ROW_HEIGHT:
        raise RuntimeError(
            "loaded libzlsx does not expose set_row_height "
            "(requires post-0.3.0 libzlsx); upgrade libzlsx"
        )
    if row_idx < 0:
        raise ValueError(f"row_idx must be >= 0, got {row_idx}")
    if row_idx > 0xFFFFFFFF:
        # ctypes c_uint32 narrowing would wrap mod 2^32 before the
        # C ABI can reject; bound-check up-front.
        raise ValueError(f"row_idx must be <= UINT32_MAX, got {row_idx}")
    rc = _ffi.lib.zlsx_sheet_writer_set_row_height(
        self._handle, int(row_idx), float(height), self._err, _ERR_BUF_LEN
    )
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_set_row_height: {_decode_err(self._err)}"
        )


def _sheet_freeze_panes_checked(self: "SheetWriter", rows: int = 0, cols: int = 0) -> None:
    """Like :py:meth:`freeze_panes` but raises :class:`ZlsxError`
    on ``RowOutOfRange`` / ``ColumnOutOfRange`` instead of clamping
    silently. Prefer this over the legacy clamping form when callers
    want to catch out-of-range inputs."""
    self._require_handle()
    if not _ffi._HAS_FREEZE_PANES_CHECKED:
        raise RuntimeError(
            "loaded libzlsx does not expose freeze_panes_checked "
            "(requires post-0.3.0 libzlsx); upgrade libzlsx"
        )
    if rows < 0 or cols < 0:
        raise ValueError(
            f"freeze_panes_checked rows/cols must be >= 0, got rows={rows} cols={cols}"
        )
    if rows > 0xFFFFFFFF or cols > 0xFFFFFFFF:
        # ctypes c_uint32 narrowing wraps mod 2^32; the checked
        # variant's typed-error promise relies on bound-checking
        # before the FFI sees the value.
        raise ValueError(
            f"freeze_panes_checked rows/cols must be <= UINT32_MAX, got rows={rows} cols={cols}"
        )
    rc = _ffi.lib.zlsx_sheet_writer_freeze_panes_checked(
        self._handle, int(rows), int(cols), self._err, _ERR_BUF_LEN
    )
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_freeze_panes_checked: {_decode_err(self._err)}"
        )


def _sheet_set_auto_filter(self: "SheetWriter", range_str: str) -> None:
    """Apply an auto-filter over ``range_str`` (A1-style, e.g. 'A1:E1')."""
    self._require_handle()
    if not _ffi._HAS_SHEET_FEATURES:
        raise RuntimeError(
            "loaded libzlsx does not expose set_auto_filter (requires 0.2.4+); "
            "upgrade libzlsx"
        )
    raw = range_str.encode("utf-8")
    buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\x00")
    rc = _ffi.lib.zlsx_sheet_writer_set_auto_filter(
        self._handle,
        ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(raw),
        self._err,
        _ERR_BUF_LEN,
    )
    # Keep buf alive through the call.
    del buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_set_auto_filter: {_decode_err(self._err)}"
        )


def _sheet_add_merged_cell(self: "SheetWriter", range_str: str) -> None:
    """Register a rectangular merged cell range (A1-style, e.g. 'A1:B2').

    Single-cell ranges, inverted corners, lowercase, and references
    past Excel's 16 384 × 1 048 576 cap are rejected with
    :class:`ZlsxError`. Multiple merges per sheet are allowed but
    must not overlap — Excel rejects overlapping pairs at file-open
    time."""
    self._require_handle()
    if not _ffi._HAS_MERGED_CELL:
        raise RuntimeError(
            "loaded libzlsx does not expose add_merged_cell (requires 0.2.5+); "
            "upgrade libzlsx"
        )
    raw = range_str.encode("utf-8")
    buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\x00")
    rc = _ffi.lib.zlsx_sheet_writer_add_merged_cell(
        self._handle,
        ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(raw),
        self._err,
        _ERR_BUF_LEN,
    )
    # Keep buf alive through the call.
    del buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_merged_cell: {_decode_err(self._err)}"
        )


def _sheet_add_hyperlink(self: "SheetWriter", range_str: str, url: str) -> None:
    """Attach an external-URL hyperlink to a cell or rectangular range.

    ``range_str`` is A1-style (``"A1"`` or ``"B2:C3"``); ``url`` is the
    external target (``http``/``https``/``mailto``/``file``/…). Both
    args are duped immediately; the URL is xml-escaped on emit, so
    query strings with ``&`` are safe. Raises :class:`ZlsxError` on
    malformed ranges (``InvalidHyperlinkRange``) or empty URLs
    (``InvalidHyperlinkUrl``)."""
    self._require_handle()
    if not _ffi._HAS_HYPERLINK:
        raise RuntimeError(
            "loaded libzlsx does not expose add_hyperlink (requires 0.2.5+); "
            "upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    url_raw = url.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    url_buf = (ctypes.c_ubyte * max(len(url_raw), 1)).from_buffer_copy(
        url_raw or b"\x00"
    )
    rc = _ffi.lib.zlsx_sheet_writer_add_hyperlink(
        self._handle,
        ctypes.cast(range_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(range_raw),
        ctypes.cast(url_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(url_raw),
        self._err,
        _ERR_BUF_LEN,
    )
    # Keep the ctypes arrays alive through the call.
    del range_buf
    del url_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_hyperlink: {_decode_err(self._err)}"
        )


def _sheet_add_internal_hyperlink(self: "SheetWriter", range_str: str, location: str) -> None:
    """Attach an internal (same-workbook) hyperlink.

    ``range_str`` is A1-style (``"A1"`` / ``"B2:C3"``). ``location``
    is the target reference Excel writes verbatim into
    ``<hyperlink location="…"/>``, e.g. ``"Sheet2!A1"`` or
    ``"'Sheet With Spaces'!B2"``. Raises :class:`ZlsxError` on
    malformed ranges (``InvalidHyperlinkRange``) or empty location
    (``InvalidHyperlinkLocation``). Requires libzlsx 0.2.7+."""
    self._require_handle()
    if not _ffi._HAS_INTERNAL_HYPERLINK:
        raise RuntimeError(
            "loaded libzlsx does not expose add_internal_hyperlink "
            "(requires 0.2.7+); upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    loc_raw = location.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    loc_buf = (ctypes.c_ubyte * max(len(loc_raw), 1)).from_buffer_copy(
        loc_raw or b"\x00"
    )
    rc = _ffi.lib.zlsx_sheet_writer_add_internal_hyperlink(
        self._handle,
        ctypes.cast(range_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(range_raw),
        ctypes.cast(loc_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(loc_raw),
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf
    del loc_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_internal_hyperlink: {_decode_err(self._err)}"
        )


def _sheet_add_comment(
    self: "SheetWriter",
    ref: str,
    author: str,
    text: str,
) -> None:
    """Attach a cell comment (note) to ``ref``.

    ``ref`` is a single-cell A1 reference (``"B2"``); ranges raise
    :class:`ZlsxError` (``InvalidCommentRef``). ``author`` shows in
    Excel's comment thread header — pass empty for anonymous. ``text``
    is the plain-text body; XML-special chars are escaped on emit.

    Requires libzlsx 0.2.6+."""
    self._require_handle()
    if not _ffi._HAS_COMMENT_WRITER:
        raise RuntimeError(
            "loaded libzlsx does not expose add_comment "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    ref_raw = ref.encode("utf-8")
    author_raw = author.encode("utf-8")
    text_raw = text.encode("utf-8")
    ref_buf = (ctypes.c_ubyte * max(len(ref_raw), 1)).from_buffer_copy(
        ref_raw or b"\x00"
    )
    author_buf = (ctypes.c_ubyte * max(len(author_raw), 1)).from_buffer_copy(
        author_raw or b"\x00"
    )
    text_buf = (ctypes.c_ubyte * max(len(text_raw), 1)).from_buffer_copy(
        text_raw or b"\x00"
    )
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)
    rc = _ffi.lib.zlsx_sheet_writer_add_comment(
        self._handle,
        ctypes.cast(ref_buf, ptr_t),
        len(ref_raw),
        ctypes.cast(author_buf, ptr_t),
        len(author_raw),
        ctypes.cast(text_buf, ptr_t),
        len(text_raw),
        self._err,
        _ERR_BUF_LEN,
    )
    del ref_buf, author_buf, text_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_comment: {_decode_err(self._err)}"
        )


def _sheet_add_data_validation_list(
    self: "SheetWriter",
    range_str: str,
    values: list,
) -> None:
    """Attach a list-type data validation (dropdown) to a cell or
    range. ``range_str`` is A1-style (``"A1"`` or ``"B2:B10"``);
    ``values`` is a non-empty iterable of strings that become the
    dropdown options. Embedded commas and bare double-quotes in
    values are rejected (Excel's list format can't represent them);
    XML-special chars like ``&``, ``<``, ``>`` are escaped on emit.
    Raises :class:`ZlsxError` on ``InvalidHyperlinkRange`` or
    ``InvalidDataValidation``."""
    self._require_handle()
    if not _ffi._HAS_DATA_VALIDATION:
        raise RuntimeError(
            "loaded libzlsx does not expose add_data_validation_list "
            "(requires 0.2.5+); upgrade libzlsx"
        )
    # Materialise to list to allow iteration multiple times.
    vals = list(values)
    if len(vals) > 256:
        raise ValueError(f"data validation list supports up to 256 values, got {len(vals)}")

    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )

    # Build parallel arrays: a `POINTER(c_ubyte)` per value + matching length.
    # Keep the underlying `c_ubyte` arrays alive via a Python-side list so
    # the C side sees valid memory for the whole call.
    raw_values: list[bytes] = [v.encode("utf-8") for v in vals]
    value_bufs = [
        (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\x00")
        for raw in raw_values
    ]
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)
    ptr_array = (ptr_t * len(vals))()
    len_array = (ctypes.c_size_t * len(vals))()
    for i, (b, raw) in enumerate(zip(value_bufs, raw_values)):
        ptr_array[i] = ctypes.cast(b, ptr_t)
        len_array[i] = len(raw)

    rc = _ffi.lib.zlsx_sheet_writer_add_data_validation_list(
        self._handle,
        ctypes.cast(range_buf, ptr_t),
        len(range_raw),
        ptr_array,
        len_array,
        len(vals),
        self._err,
        _ERR_BUF_LEN,
    )
    # Keep buffers alive through the call.
    del range_buf, value_bufs, ptr_array, len_array
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_data_validation_list: {_decode_err(self._err)}"
        )


# Writer-side kind / op code tables mirror `ZLSX_DV_KIND_*` / `OP_*`.
# Kept separate from the reader-side `_DV_KIND_FROM_CODE` dict to make
# intent explicit (writer rejects list / unknown / custom codes here —
# list has its own entry point, custom uses `_sheet_add_data_validation_custom`,
# unknown is a forward-compat marker not a user-writeable kind).
_DV_WRITER_KIND_CODES = {
    "whole": 1,
    "decimal": 2,
    "date": 3,
    "time": 4,
    "text_length": 5,
}
_DV_WRITER_OP_CODES = {
    "between": 0,
    "not_between": 1,
    "equal": 2,
    "not_equal": 3,
    "less_than": 4,
    "less_than_or_equal": 5,
    "greater_than": 6,
    "greater_than_or_equal": 7,
}

#: Valid operator strings accepted by ``SheetWriter.add_data_validation_numeric``
#: and ``SheetWriter.add_conditional_format_cell_is``. Exposed as a
#: public frozenset so callers can introspect without reading tests.
CF_OPERATORS = frozenset(_DV_WRITER_OP_CODES.keys())


def _sheet_add_data_validation_numeric(
    self: "SheetWriter",
    range_str: str,
    kind: str,
    op: str,
    formula1: str,
    formula2: str | None = None,
) -> None:
    """Attach a numeric / date / time / text-length data validation.

    ``kind`` is one of ``"whole"``, ``"decimal"``, ``"date"``,
    ``"time"``, ``"text_length"``. ``op`` is one of ``"between"``,
    ``"not_between"``, ``"equal"``, ``"not_equal"``, ``"less_than"``,
    ``"less_than_or_equal"``, ``"greater_than"``,
    ``"greater_than_or_equal"``. ``formula2`` is required for
    ``between`` / ``not_between`` and must be ``None`` for the others
    (the C side rejects mismatches with ``InvalidDataValidation``).

    Raises :class:`ZlsxError` on invalid range / formula /
    two-formula mismatch, :class:`ValueError` on unknown kind / op."""
    self._require_handle()
    if not _ffi._HAS_DATA_VALIDATION_EXT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_data_validation_numeric "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    kind_code = _DV_WRITER_KIND_CODES.get(kind)
    if kind_code is None:
        raise ValueError(
            f"unknown data validation kind {kind!r}; expected one of "
            f"{sorted(_DV_WRITER_KIND_CODES)}"
        )
    op_code = _DV_WRITER_OP_CODES.get(op)
    if op_code is None:
        raise ValueError(
            f"unknown data validation operator {op!r}; expected one of "
            f"{sorted(_DV_WRITER_OP_CODES)}"
        )

    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)

    f1_raw = formula1.encode("utf-8")
    f1_buf = (ctypes.c_ubyte * max(len(f1_raw), 1)).from_buffer_copy(
        f1_raw or b"\x00"
    )

    if formula2 is None:
        f2_ptr = ptr_t()  # NULL
        f2_len = 0
        f2_buf = None
    else:
        f2_raw = formula2.encode("utf-8")
        f2_buf = (ctypes.c_ubyte * max(len(f2_raw), 1)).from_buffer_copy(
            f2_raw or b"\x00"
        )
        f2_ptr = ctypes.cast(f2_buf, ptr_t)
        f2_len = len(f2_raw)

    rc = _ffi.lib.zlsx_sheet_writer_add_data_validation_numeric(
        self._handle,
        ctypes.cast(range_buf, ptr_t),
        len(range_raw),
        kind_code,
        op_code,
        ctypes.cast(f1_buf, ptr_t),
        len(f1_raw),
        f2_ptr,
        f2_len,
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf, f1_buf, f2_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_data_validation_numeric: {_decode_err(self._err)}"
        )


def _sheet_add_data_validation_custom(
    self: "SheetWriter",
    range_str: str,
    formula: str,
) -> None:
    """Attach a custom-formula data validation. ``formula`` is any
    Excel-parseable boolean expression — referenced cells get xml-
    escaped on emit. Empty formula raises :class:`ZlsxError`
    (``InvalidDataValidation``)."""
    self._require_handle()
    if not _ffi._HAS_DATA_VALIDATION_EXT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_data_validation_custom "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    formula_raw = formula.encode("utf-8")
    formula_buf = (ctypes.c_ubyte * max(len(formula_raw), 1)).from_buffer_copy(
        formula_raw or b"\x00"
    )
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)
    rc = _ffi.lib.zlsx_sheet_writer_add_data_validation_custom(
        self._handle,
        ctypes.cast(range_buf, ptr_t),
        len(range_raw),
        ctypes.cast(formula_buf, ptr_t),
        len(formula_raw),
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf, formula_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_data_validation_custom: {_decode_err(self._err)}"
        )


def _sheet_add_conditional_format_cell_is(
    self: "SheetWriter",
    range_str: str,
    op: str,
    formula1: str,
    formula2: str | None,
    dxf_id: int,
) -> None:
    """Attach a cellIs-type conditional-format rule. ``op`` is a
    writer-DV-style operator string (``"between"`` / ``"equal"`` /
    ``"greater_than"`` etc.). ``formula2`` is required for
    ``"between"`` / ``"not_between"`` and must be None otherwise.
    ``dxf_id`` comes from :meth:`Writer.add_dxf`.

    Requires libzlsx 0.2.6+."""
    self._require_handle()
    if not _ffi._HAS_CONDITIONAL_FORMAT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_conditional_format_cell_is "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    op_code = _DV_WRITER_OP_CODES.get(op)
    if op_code is None:
        raise ValueError(
            f"unknown conditional-format operator {op!r}; expected one of "
            f"{sorted(_DV_WRITER_OP_CODES)}"
        )
    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    f1_raw = formula1.encode("utf-8")
    f1_buf = (ctypes.c_ubyte * max(len(f1_raw), 1)).from_buffer_copy(
        f1_raw or b"\x00"
    )
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)
    if formula2 is None:
        f2_ptr = ptr_t()
        f2_len = 0
        f2_buf = None
    else:
        f2_raw = formula2.encode("utf-8")
        f2_buf = (ctypes.c_ubyte * max(len(f2_raw), 1)).from_buffer_copy(
            f2_raw or b"\x00"
        )
        f2_ptr = ctypes.cast(f2_buf, ptr_t)
        f2_len = len(f2_raw)

    rc = _ffi.lib.zlsx_sheet_writer_add_conditional_format_cell_is(
        self._handle,
        ctypes.cast(range_buf, ptr_t),
        len(range_raw),
        op_code,
        ctypes.cast(f1_buf, ptr_t),
        len(f1_raw),
        f2_ptr,
        f2_len,
        dxf_id,
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf, f1_buf, f2_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_conditional_format_cell_is: {_decode_err(self._err)}"
        )


def _sheet_add_conditional_format_expression(
    self: "SheetWriter",
    range_str: str,
    formula: str,
    dxf_id: int,
) -> None:
    """Attach an expression-type conditional-format rule. Same error
    semantics as :meth:`add_conditional_format_cell_is` minus the
    operator + formula2."""
    self._require_handle()
    if not _ffi._HAS_CONDITIONAL_FORMAT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_conditional_format_expression "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    formula_raw = formula.encode("utf-8")
    formula_buf = (ctypes.c_ubyte * max(len(formula_raw), 1)).from_buffer_copy(
        formula_raw or b"\x00"
    )
    ptr_t = ctypes.POINTER(ctypes.c_ubyte)
    rc = _ffi.lib.zlsx_sheet_writer_add_conditional_format_expression(
        self._handle,
        ctypes.cast(range_buf, ptr_t),
        len(range_raw),
        ctypes.cast(formula_buf, ptr_t),
        len(formula_raw),
        dxf_id,
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf, formula_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_conditional_format_expression: {_decode_err(self._err)}"
        )


SheetWriter.set_column_width = _sheet_set_column_width   # type: ignore[attr-defined]
SheetWriter.set_row_height = _sheet_set_row_height       # type: ignore[attr-defined]
SheetWriter.freeze_panes = _sheet_freeze_panes           # type: ignore[attr-defined]
SheetWriter.freeze_panes_checked = _sheet_freeze_panes_checked  # type: ignore[attr-defined]
SheetWriter.set_auto_filter = _sheet_set_auto_filter     # type: ignore[attr-defined]
SheetWriter.add_merged_cell = _sheet_add_merged_cell     # type: ignore[attr-defined]
SheetWriter.add_hyperlink = _sheet_add_hyperlink         # type: ignore[attr-defined]
SheetWriter.add_internal_hyperlink = _sheet_add_internal_hyperlink  # type: ignore[attr-defined]
SheetWriter.add_comment = _sheet_add_comment             # type: ignore[attr-defined]
SheetWriter.add_data_validation_list = _sheet_add_data_validation_list  # type: ignore[attr-defined]
SheetWriter.add_data_validation_numeric = _sheet_add_data_validation_numeric  # type: ignore[attr-defined]
SheetWriter.add_data_validation_custom = _sheet_add_data_validation_custom  # type: ignore[attr-defined]
SheetWriter.add_conditional_format_cell_is = _sheet_add_conditional_format_cell_is  # type: ignore[attr-defined]
SheetWriter.add_conditional_format_expression = _sheet_add_conditional_format_expression  # type: ignore[attr-defined]


def _sheet_add_conditional_format_color_scale(
    self: "SheetWriter",
    range_str: str,
    low_color_argb: int,
    mid_color_argb: int | None,
    high_color_argb: int,
) -> None:
    """Attach a color-scale conditional format. 3-stop gradient when
    ``mid_color_argb`` is non-None (min → mid @ 50th percentile → max);
    2-stop (min → max) when None. No dxf_id needed.

    Requires libzlsx 0.2.6+."""
    self._require_handle()
    if not _ffi._HAS_CF_GRADIENT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_conditional_format_color_scale "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    rc = _ffi.lib.zlsx_sheet_writer_add_conditional_format_color_scale(
        self._handle,
        ctypes.cast(range_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(range_raw),
        int(low_color_argb),
        1 if mid_color_argb is not None else 0,
        int(mid_color_argb) if mid_color_argb is not None else 0,
        int(high_color_argb),
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_conditional_format_color_scale: {_decode_err(self._err)}"
        )


def _sheet_add_conditional_format_data_bar(
    self: "SheetWriter",
    range_str: str,
    color_argb: int,
) -> None:
    """Attach a data-bar conditional format. `color_argb` is the bar
    fill — Excel's default is ``0xFF638EC6``."""
    self._require_handle()
    if not _ffi._HAS_CF_GRADIENT:
        raise RuntimeError(
            "loaded libzlsx does not expose add_conditional_format_data_bar "
            "(requires 0.2.6+); upgrade libzlsx"
        )
    range_raw = range_str.encode("utf-8")
    range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(
        range_raw or b"\x00"
    )
    rc = _ffi.lib.zlsx_sheet_writer_add_conditional_format_data_bar(
        self._handle,
        ctypes.cast(range_buf, ctypes.POINTER(ctypes.c_ubyte)),
        len(range_raw),
        int(color_argb),
        self._err,
        _ERR_BUF_LEN,
    )
    del range_buf
    if rc != 0:
        raise ZlsxError(
            f"zlsx_sheet_writer_add_conditional_format_data_bar: {_decode_err(self._err)}"
        )


SheetWriter.add_conditional_format_color_scale = _sheet_add_conditional_format_color_scale  # type: ignore[attr-defined]
SheetWriter.add_conditional_format_data_bar = _sheet_add_conditional_format_data_bar  # type: ignore[attr-defined]


def _border_style_code(side: "BorderSide") -> int:
    if side.style not in _BORDER_STYLE_VALUES:
        raise ValueError(f"unknown border style: {side.style!r}")
    return _BORDER_STYLE_VALUES[side.style]


def _style_spec(style: "Style"):
    """A :class:`Style` as the ``zlsx_style_t`` the C ABI reads — the one
    marshalling :meth:`Writer.add_style` and :meth:`Editor.add_style`
    share. Returns ``(spec, keepalive)``: hold ``keepalive`` until the
    call returns (the spec borrows the two string buffers)."""
    flags = 0
    if style.font_size is not None:
        flags |= _ffi.FONT_SIZE_SET
    if style.font_color_argb is not None:
        flags |= _ffi.FONT_COLOR_SET
    if style.fill_fg_argb is not None:
        flags |= _ffi.FILL_FG_SET
    if style.fill_bg_argb is not None:
        flags |= _ffi.FILL_BG_SET

    # Distinguish "unset" (None) from "empty string": the C boundary
    # reads `*_len == 0` as unset, so the empty string — invalid — is
    # refused HERE, before any part is read, under the writer's own
    # name (InvalidFontName / InvalidNumberFormat); every other text
    # rule is the Zig side's (r33 A-PY-3304).
    if style.font_name is None:
        name_bytes = b""
    elif style.font_name == "":
        raise ZlsxError("InvalidFontName")
    else:
        name_bytes = style.font_name.encode("utf-8")

    if style.number_format is None:
        num_fmt_bytes = b""
    elif style.number_format == "":
        raise ZlsxError("InvalidNumberFormat")
    else:
        num_fmt_bytes = style.number_format.encode("utf-8")
    # Keep the bytes buffer alive through the FFI call.
    name_buf = (ctypes.c_ubyte * max(len(name_bytes), 1)).from_buffer_copy(
        name_bytes or b"\x00"
    )
    num_fmt_buf = (ctypes.c_ubyte * max(len(num_fmt_bytes), 1)).from_buffer_copy(
        num_fmt_bytes or b"\x00"
    )

    if style.alignment_horizontal not in _HALIGN_VALUES:
        raise ValueError(
            f"unknown alignment_horizontal: {style.alignment_horizontal!r}"
        )
    if style.fill_pattern not in _PATTERN_VALUES:
        raise ValueError(
            f"unknown fill_pattern: {style.fill_pattern!r}"
        )

    flags2 = 0
    if style.border_left.color_argb is not None:
        flags2 |= _ffi.BORDER_LEFT_COLOR_SET
    if style.border_right.color_argb is not None:
        flags2 |= _ffi.BORDER_RIGHT_COLOR_SET
    if style.border_top.color_argb is not None:
        flags2 |= _ffi.BORDER_TOP_COLOR_SET
    if style.border_bottom.color_argb is not None:
        flags2 |= _ffi.BORDER_BOTTOM_COLOR_SET
    if style.border_diagonal.color_argb is not None:
        flags2 |= _ffi.BORDER_DIAGONAL_COLOR_SET

    spec = _ffi.CStyle(
        font_bold=1 if style.font_bold else 0,
        font_italic=1 if style.font_italic else 0,
        alignment_horizontal=_HALIGN_VALUES[style.alignment_horizontal],
        wrap_text=1 if style.wrap_text else 0,
        flags=flags,
        fill_pattern=_PATTERN_VALUES[style.fill_pattern],
        flags2=flags2,
        font_size=float(style.font_size or 0.0),
        font_color_argb=_check_argb("font_color_argb", style.font_color_argb),
        fill_fg_argb=_check_argb("fill_fg_argb", style.fill_fg_argb),
        fill_bg_argb=_check_argb("fill_bg_argb", style.fill_bg_argb),
        border_left_style=_border_style_code(style.border_left),
        border_right_style=_border_style_code(style.border_right),
        border_top_style=_border_style_code(style.border_top),
        border_bottom_style=_border_style_code(style.border_bottom),
        border_diagonal_style=_border_style_code(style.border_diagonal),
        diagonal_up=1 if style.diagonal_up else 0,
        diagonal_down=1 if style.diagonal_down else 0,
        border_left_color_argb=_check_argb("border_left.color_argb", style.border_left.color_argb),
        border_right_color_argb=_check_argb("border_right.color_argb", style.border_right.color_argb),
        border_top_color_argb=_check_argb("border_top.color_argb", style.border_top.color_argb),
        border_bottom_color_argb=_check_argb("border_bottom.color_argb", style.border_bottom.color_argb),
        border_diagonal_color_argb=_check_argb("border_diagonal.color_argb", style.border_diagonal.color_argb),
        font_name_ptr=ctypes.cast(name_buf, ctypes.POINTER(ctypes.c_ubyte)),
        font_name_len=len(name_bytes),
        num_fmt_ptr=ctypes.cast(num_fmt_buf, ctypes.POINTER(ctypes.c_ubyte)),
        num_fmt_len=len(num_fmt_bytes),
    )
    return spec, (name_buf, num_fmt_buf)


def _dxf_spec(dxf: "Dxf") -> "_ffi.CDxf":
    """A :class:`Dxf` as the ``zlsx_dxf_t`` the C ABI reads — shared by
    :meth:`Writer.add_dxf` and :meth:`Editor.add_dxf`."""
    def _side(s: "BorderSide") -> "_ffi.CDxfBorderSide":
        style_code = _BORDER_STYLE_VALUES.get(s.style, 0)
        return _ffi.CDxfBorderSide(
            style=style_code,
            has_color=1 if s.color_argb is not None else 0,
            _pad=(ctypes.c_uint8 * 2)(0, 0),
            color_argb=s.color_argb or 0,
        )

    c = _ffi.CDxf(
        bold=1 if dxf.font_bold else 0,
        italic=1 if dxf.font_italic else 0,
        has_color=1 if dxf.font_color_argb is not None else 0,
        has_fill=1 if dxf.fill_fg_argb is not None else 0,
        color_argb=dxf.font_color_argb or 0,
        fill_fg_argb=dxf.fill_fg_argb or 0,
        has_size=1 if dxf.font_size is not None else 0,
        _pad=(ctypes.c_uint8 * 3)(0, 0, 0),
        size=dxf.font_size if dxf.font_size is not None else 0.0,
        border_left=_side(dxf.border_left),
        border_right=_side(dxf.border_right),
        border_top=_side(dxf.border_top),
        border_bottom=_side(dxf.border_bottom),
    )
    return c


class Writer:
    """A xlsx workbook under construction.

    Use :func:`zlsx.write` to construct one. Finalise by calling
    :meth:`save` with a target path, then :meth:`close` to release
    resources. The context-manager protocol wraps this: ``with
    zlsx.write("out.xlsx") as w:`` saves automatically on clean exit.

    Writes strings, integers, floats, booleans, and empties; styles
    via :meth:`add_style` (bold/italic, fonts, fills, borders,
    alignment, wrap, number formats) and conditional-format dxfs via
    :meth:`add_dxf`. Per-sheet attachments include
    ``set_column_width``, ``freeze_panes``, ``set_auto_filter``,
    ``add_merged_cell``, ``add_hyperlink`` (external URLs),
    ``add_internal_hyperlink`` (workbook-internal targets),
    ``add_comment``, ``add_data_validation_{list,numeric,custom}``,
    ``add_conditional_format_{cell_is,expression,color_scale,data_bar}``,
    ``write_rich_row`` for inline rich-text runs, and
    ``write_row_with_formulas`` for formula cells with cached values.
    Editing an existing workbook is :class:`Editor` / :func:`edit`.
    """

    def __init__(self, path: Union[str, Path, None] = None):
        self._path = Path(path) if path is not None else None
        self._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        self._handle = _ffi.lib.zlsx_writer_create(self._err, _ERR_BUF_LEN)
        if not self._handle:
            raise ZlsxError(f"zlsx_writer_create: {_decode_err(self._err)}")
        # Track sheets so we can surface their names in Python.
        self._sheets: list[SheetWriter] = []

    def add_sheet(self, name: str) -> SheetWriter:
        """Add a sheet. The returned :class:`SheetWriter` is owned by
        this Writer — it becomes invalid after :meth:`close` (or the
        end of a ``with`` block)."""
        name_bytes = name.encode("utf-8")
        sw_handle = _ffi.lib.zlsx_writer_add_sheet(
            self._handle, name_bytes, len(name_bytes), self._err, _ERR_BUF_LEN
        )
        if not sw_handle:
            raise ZlsxError(f"zlsx_writer_add_sheet({name!r}): {_decode_err(self._err)}")
        sw = SheetWriter(self, sw_handle)
        self._sheets.append(sw)
        return sw

    def add_defined_name(
        self,
        name: str,
        refers_to: str,
        local_sheet_id: int | None = None,
        hidden: bool = False,
    ) -> None:
        """Register a workbook-level (or sheet-scoped) defined name.

        ``local_sheet_id`` ``None`` means workbook-scope; an integer
        ≥ 0 means a 0-based sheet index (must resolve at :meth:`save`
        time). ``hidden=True`` emits ``hidden="1"`` (the convention
        for ``_xlnm.Print_Area`` and similar built-in names).

        Raises :class:`ZlsxError` on ``InvalidDefinedName``,
        ``InvalidDefinedNameRefersTo``, or ``DuplicateDefinedName``
        (case-insensitive duplicate within the same scope).
        """
        if self._handle is None:
            raise ZlsxError("Writer is closed")
        if not _ffi._HAS_DEFINED_NAME:
            raise RuntimeError(
                "loaded libzlsx does not expose add_defined_name "
                "(requires post-0.3.0 libzlsx); upgrade libzlsx"
            )
        name_raw = name.encode("utf-8")
        refers_raw = refers_to.encode("utf-8")
        name_buf = (ctypes.c_ubyte * max(len(name_raw), 1)).from_buffer_copy(
            name_raw or b"\x00"
        )
        refers_buf = (ctypes.c_ubyte * max(len(refers_raw), 1)).from_buffer_copy(
            refers_raw or b"\x00"
        )
        ptr_t = ctypes.POINTER(ctypes.c_ubyte)
        # Negative sheet id signals workbook scope to the C ABI.
        lsi: int = -1 if local_sheet_id is None else int(local_sheet_id)
        if local_sheet_id is not None:
            if local_sheet_id < 0:
                raise ValueError(
                    f"local_sheet_id must be >= 0 or None, got {local_sheet_id}"
                )
            # The C ABI uses a signed int32 with negative = workbook
            # scope. Values >= 2**31 wrap to negative through ctypes
            # and would silently turn a sheet-scoped name into a
            # workbook-scoped one. Reject above the int32 cap.
            if local_sheet_id > 0x7FFFFFFF:
                raise ValueError(
                    f"local_sheet_id must be <= INT32_MAX, got {local_sheet_id}"
                )
        rc = _ffi.lib.zlsx_writer_add_defined_name(
            self._handle,
            ctypes.cast(name_buf, ptr_t),
            len(name_raw),
            ctypes.cast(refers_buf, ptr_t),
            len(refers_raw),
            lsi,
            1 if hidden else 0,
            self._err,
            _ERR_BUF_LEN,
        )
        del name_buf, refers_buf
        if rc != 0:
            raise ZlsxError(
                f"zlsx_writer_add_defined_name({name!r}): {_decode_err(self._err)}"
            )

    def add_style(self, style: "Style") -> int:
        """Register a cell style and return its 1-based index. Pass the
        returned value via ``styles=[…]`` to :meth:`SheetWriter.write_row`.
        Duplicate registrations return the same index.

        If the Style only sets ``font_bold``/``font_italic`` we call the
        stage-1 ``zlsx_writer_add_style`` for backward compatibility with
        libzlsx 0.2.3. Any stage-2 field (size, name, color, alignment,
        wrap_text) promotes the call to ``zlsx_writer_add_style_ex``
        (libzlsx 0.2.4+). Raises :class:`ZlsxError` ``InvalidFontName`` /
        ``InvalidNumberFormat`` for an empty font name or format (judged
        here, before any call — on C an empty value is "unset") and for
        one that is not XML text throughout (a C0 control other than
        tab, LF or CR, U+FFFE / U+FFFF; 0.9.0+), ``InvalidFontSize`` for
        a non-finite or non-positive font size — the text and size rules
        :meth:`Editor.add_style` folds to ``InvalidStyle``."""
        if not _ffi._HAS_STYLES:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_writer_add_style "
                "(requires 0.2.4+); upgrade libzlsx"
            )

        has_border = (
            style.border_left.style != "none"
            or style.border_right.style != "none"
            or style.border_top.style != "none"
            or style.border_bottom.style != "none"
            or style.border_diagonal.style != "none"
            or style.diagonal_up
            or style.diagonal_down
        )

        needs_ex = (
            style.font_size is not None
            or style.font_name is not None
            or style.font_color_argb is not None
            or style.alignment_horizontal != "general"
            or style.wrap_text
            or style.fill_pattern != "none"
            or style.fill_fg_argb is not None
            or style.fill_bg_argb is not None
            or has_border
            or style.number_format is not None
        )

        out_idx = ctypes.c_uint32(0)

        if not needs_ex:
            rc = _ffi.lib.zlsx_writer_add_style(
                self._handle,
                1 if style.font_bold else 0,
                1 if style.font_italic else 0,
                ctypes.byref(out_idx),
                self._err,
                _ERR_BUF_LEN,
            )
            if rc != 0:
                raise ZlsxError(f"zlsx_writer_add_style: {_decode_err(self._err)}")
            return int(out_idx.value)

        if not _ffi._HAS_STYLES_EX:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_writer_add_style_ex "
                "(requires 0.2.4+) — stage-2 style fields need the newer dylib"
            )

        spec, keepalive = _style_spec(style)
        rc = _ffi.lib.zlsx_writer_add_style_ex(
            self._handle,
            ctypes.byref(spec),
            ctypes.byref(out_idx),
            self._err,
            _ERR_BUF_LEN,
        )
        # The spec borrows the string buffers until the call returns.
        del keepalive
        if rc != 0:
            raise ZlsxError(f"zlsx_writer_add_style_ex: {_decode_err(self._err)}")
        return int(out_idx.value)

    def save(
        self,
        path: Union[str, Path, None] = None,
        recalculate: "Optional[RecalcOptions]" = None,
    ) -> "Optional[RecalcReport]":
        """Write the workbook to disk. Uses the path passed to
        :func:`zlsx.write` if none is provided here.

        ``recalculate=RecalcOptions(...)`` routes the save through the
        recalc orchestrator (§5.7.9): the fresh archive is emitted to
        memory, opened, recalculated, and committed atomically — every
        cached formula value in the destination is one the engine
        computed. Returns the :class:`RecalcReport` then, ``None``
        otherwise. Requires libzlsx 0.8.0+."""
        target = Path(path) if path is not None else self._path
        if target is None:
            raise ValueError("no save path: pass one to zlsx.write() or Writer.save()")
        raw = str(target).encode("utf-8")
        if recalculate is None:
            rc = _ffi.lib.zlsx_writer_save(
                self._handle, raw, len(raw), self._err, _ERR_BUF_LEN
            )
            if rc != 0:
                raise ZlsxError(f"zlsx_writer_save({target!r}): {_decode_err(self._err)}")
            return None
        if not _ffi._HAS_WRITER_RECALC:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_writer_save_with_recalc "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        opts = recalculate
        token = _new_cancel_token(self._err)
        try:
            run = _build_run(opts.now, opts.utc_offset_min, opts.seed, opts.mode,
                             opts.profile, "da", opts.on_unsupported, opts.timeout,
                             token)
            report, diag = _fresh_report_and_diag()
            pptr, pkeep = _path_as_ubyte(raw)

            def invoke():
                return _ffi.lib.zlsx_writer_save_with_recalc(
                    self._handle, pptr, len(raw), ctypes.byref(run),
                    ctypes.byref(report), ctypes.byref(diag),
                    self._err, _ERR_BUF_LEN,
                )

            result = _drive_recalc("zlsx_writer_save_with_recalc", invoke,
                                   token, opts.timeout, report, diag, self._err)
            del pkeep
            return result
        finally:
            if token is not None:
                _ffi.lib.zlsx_cancel_token_free(token)

    def to_bytes(self) -> bytes:
        """Serialise the workbook and return it as ``bytes`` instead of
        writing a file — the writer-side mirror of :func:`open_bytes`.

        Byte-for-byte identical to what :meth:`save` would have written,
        so anything that consumes an xlsx file consumes this. Use it when
        there is no usable filesystem to save through — a Spark executor
        writing to object storage, an upload body, an in-process pipeline
        that never wants a temp file::

            with zlsx.write() as w:
                w.add_sheet("Report").write_row(["ok"])
                payload = w.to_bytes()

        The Writer stays usable: append more rows and call again, or
        :meth:`save` to disk as well. Requires libzlsx 0.8.0+.
        """
        if not _ffi._HAS_SAVE_TO_BUFFER:
            raise RuntimeError(
                "loaded libzlsx does not expose writer save-to-buffer "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        if not self._handle:
            raise ZlsxError("writer is closed")

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        rc = _ffi.lib.zlsx_writer_save_to_buffer(
            self._handle,
            ctypes.byref(out_ptr),
            ctypes.byref(out_len),
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_writer_save_to_buffer: {_decode_err(self._err)}")
        try:
            # One copy, at a length the callee reported. ctypes.string_at
            # is length-delimited, so embedded NULs (every deflate stream
            # has them) survive.
            return ctypes.string_at(out_ptr, out_len.value)
        finally:
            _ffi.lib.zlsx_buffer_free(out_ptr, out_len)

    def add_dxf(self, dxf: "Dxf") -> int:
        """Register a differential format for conditional-formatting
        rules and return its dxf id. Content-dedup'd — same
        :class:`Dxf` returns the same id. Requires libzlsx 0.2.6+.
        A non-finite or non-positive font size raises :class:`ZlsxError`
        ``InvalidFontSize`` (the rule :meth:`add_style` keeps; 0.9.0+)."""
        if not _ffi._HAS_CONDITIONAL_FORMAT:
            raise RuntimeError(
                "loaded libzlsx does not expose add_dxf "
                "(requires 0.2.6+); upgrade libzlsx"
            )

        c = _dxf_spec(dxf)
        out_id = ctypes.c_uint32(0)
        rc = _ffi.lib.zlsx_writer_add_dxf(
            self._handle,
            ctypes.byref(c),
            ctypes.byref(out_id),
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_writer_add_dxf: {_decode_err(self._err)}")
        return int(out_id.value)

    def close(self) -> None:
        """Release all writer state. Any :class:`SheetWriter` obtained
        from this Writer becomes invalid after close()."""
        if self._handle:
            _ffi.lib.zlsx_writer_close(self._handle)
            self._handle = None
            for sw in self._sheets:
                sw._handle = None
            self._sheets.clear()

    def __enter__(self) -> "Writer":
        return self

    def __exit__(self, exc_type, *exc_info) -> None:
        # Save on clean exit; propagate any exception. Always close.
        try:
            if exc_type is None and self._path is not None:
                self.save()
        finally:
            self.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            pass


def write(path: Union[str, Path, None] = None) -> Writer:
    """Begin a new xlsx workbook.

    If ``path`` is provided and this Writer is used as a context
    manager, the workbook is saved automatically on clean exit::

        with zlsx.write("out.xlsx") as w:
            sheet = w.add_sheet("Summary")
            sheet.write_row(["Name", "Count"])
            sheet.write_row(["Alice", 42])
    """
    return Writer(path)


# ─── Formula engine (M9a2) ───────────────────────────────────────────
#
# The Python face of the zlsx_status_v1 exports: recalculate / evaluate
# / save_with_recalc / save_to_buffer / mark_recalc_on_load on Editor,
# Writer.save(recalculate=...), and FormulaSpec on
# SheetWriter.write_row_with_formulas. Every call that receives
# library-owned memory releases it in a ``finally``; cancellable calls
# run on a worker thread so Ctrl-C and timeouts reach the engine as a
# token trigger rather than a blocked signal handler.


class ExcelError(str):
    """An Excel error *value* (e.g. ``#DIV/0!``) — a successful result,
    never a Python exception (``ZlsxError`` stays the exception type).
    Behaves as its spelling; ``isinstance(x, ExcelError)`` is the test."""

    __slots__ = ()

    def __repr__(self) -> str:  # pragma: no cover - cosmetic
        return f"ExcelError({str.__repr__(self)})"


@dataclass(frozen=True)
class CensusEntry:
    """One §5.7.7 census entry: a construct the engine could not
    implement, and where it was. ``row`` is 1-based; 0 means the entry
    is not about a cell. ``col`` is 0-based."""

    plane: str
    sheet: int
    row: int
    col: int


class ZlsxRefusal(ZlsxError):
    """A typed refusal (C status ``ZLSX_REFUSED``, -2): a statement
    about the workbook, not about the call. zlsx refused rather than
    guess — an edit that would land inside a pivot's footprint, a sheet
    name the workbook already has, a table-column name another column
    holds, the last sheet, a part it cannot read, a pivot graph it
    cannot read whole. ``error_name`` is
    the Zig error name (``"RowEditUnsafeForSheet"``,
    ``"DuplicateSheetName"``, ``"CannotDeleteLastSheet"``,
    ``"RecalcRequiresReopen"`` — a recalc transaction over a generation
    a mutator installed into, :meth:`Editor.mark_recalc_on_load` — …);
    the structural vocabulary is listed on :meth:`Editor.insert_row`.
    Statements about the call (an index off the grid, a sheet, table or
    column that does not exist, an edit on a sheet with unsaved cell
    writes) raise a plain :class:`ZlsxError`."""

    def __init__(self, error_name: str, message: Optional[str] = None):
        super().__init__(message or error_name)
        self.error_name = error_name


class ZlsxFormulaRefusal(ZlsxRefusal):
    """A typed Plane-2 refusal (status -2) from the formula engine: it
    refused the run rather than guessing. ``error_name`` is the Zig
    error name (e.g. ``"FormulaUnsupportedFunction"``); ``cells`` lists
    the refusing cells as ``(sheet, row, col)`` (row 1-based, col
    0-based); ``census`` carries the full entries."""

    def __init__(
        self,
        error_name: str,
        cells: List[Tuple[int, int, int]],
        census: List[CensusEntry],
    ):
        at = f" at {len(cells)} cell(s)" if cells else ""
        super().__init__(error_name, f"{error_name}{at}")
        self.cells = cells
        self.census = census


@dataclass(frozen=True)
class Resolved:
    """The §5.5 echo: the exact context a run resolved to. Replaying
    these values reproduces the run exactly — including one whose
    ``now``/``seed`` were defaulted by the binding."""

    now: int
    utc_offset_min: int
    seed: int
    mode: str
    profile: str
    dialect: Optional[str]
    anchor: Optional[Tuple[int, int]] = None


@dataclass(frozen=True)
class Matrix:
    """A rectangular evaluation result. ``cells`` is a list of rows;
    each cell is ``float``/``str``/``bool``/:class:`ExcelError` (blanks
    publish as 0, §12.2)."""

    rows: int
    cols: int
    cells: list


@dataclass(frozen=True)
class EvalResult:
    """What :meth:`Editor.evaluate` returns: the value plus the
    resolved-context echo that makes it reproducible."""

    value: object
    resolved: Resolved


@dataclass(frozen=True)
class RecalcReport:
    """What a recalculation did (§5.7.8). ``cancelled_late`` is
    binding-level truth: the cancellation (Ctrl-C or timeout) arrived
    only after the commit point, so the transaction completed."""

    sheets_patched: int
    cells_written: int
    passes: int
    non_converged_cells: int
    dynamic_passes: int
    kept_stale: bool
    calc_chain_removed: bool
    census: List[CensusEntry]
    census_truncated: bool
    retained_generations: int
    retained_bytes: int
    durability_warning: bool
    durability_errno: int
    resolved: Optional[Resolved]
    cancelled_late: bool = False


@dataclass(frozen=True)
class RecalcOptions:
    """The recalc context :meth:`Writer.save` composes through the
    orchestrator. Field semantics match :meth:`Editor.recalculate`."""

    now: object = None
    utc_offset_min: int = 0
    seed: Optional[int] = None
    mode: str = "excel"
    profile: str = "windows_1252"
    on_unsupported: str = "refuse"
    timeout: Optional[float] = None


@dataclass(frozen=True)
class FormulaSpec:
    """One cell's formula for ``write_row_with_formulas``: the text
    (no leading ``=``), the dialect, and — for ``"cse"`` only — the
    declared rectangle whose top-left must be the carrying cell."""

    text: str
    dialect: str = "scalar"
    ref: Optional[str] = None

    def __post_init__(self):
        if self.dialect not in ("scalar", "dynamic_array", "cse"):
            raise ValueError(f"unknown formula dialect {self.dialect!r}")
        if (self.dialect == "cse") != (self.ref is not None):
            raise ValueError("ref is required for dialect='cse' and illegal otherwise")
        if not self.text:
            raise ValueError("formula text must be non-empty; pass None for a value cell")

    @classmethod
    def cse(cls, text: str, ref: str) -> "FormulaSpec":
        return cls(text, "cse", ref)


_MODE_CODES = {"excel": 0, "ieee": 1}
_PROFILE_CODES = {"windows_1252": 0}
_DIALECT_CODES = {"da": 0, "dynamic_array": 0, "legacy": 1}
_ON_UNSUPPORTED_CODES = {"refuse": 0, "keep_stale_and_mark": 1}
_FORMULA_DIALECT_CODES = {
    "scalar": _ffi.ZLSX_FORMULA_SCALAR,
    "dynamic_array": _ffi.ZLSX_FORMULA_DYNAMIC_ARRAY,
    "cse": _ffi.ZLSX_FORMULA_CSE,
}


def engine_fingerprint() -> str:
    """The engine identity string (§12.4): semver + rule versions +
    target triple + build hash. Two processes may share recalc results
    only when these match."""
    if not _ffi._HAS_FINGERPRINT:
        raise RuntimeError(
            "loaded libzlsx does not expose zlsx_engine_fingerprint "
            "(requires 0.8.0+); upgrade libzlsx"
        )
    return _ffi.lib.zlsx_engine_fingerprint().decode("utf-8")


def _code_for(table, value, what):
    try:
        return table[value]
    except KeyError:
        raise ValueError(f"unknown {what} {value!r}; expected one of {sorted(table)}") from None


def _resolve_now(now) -> int:
    """None = the binding reads the clock (caller-side acquisition; the
    library itself never does — §5.5). datetime = its epoch millis
    (naive datetimes use the local zone); int/float = epoch millis."""
    if now is None:
        return time.time_ns() // 1_000_000
    if isinstance(now, _datetime):
        return int(now.timestamp() * 1000)
    return int(now)


def _resolve_seed(seed) -> int:
    if seed is None:
        return int.from_bytes(os.urandom(8), "little")
    return int(seed) & 0xFFFFFFFFFFFFFFFF


def _build_run(now, utc_offset_min, seed, mode, profile, dialect, on_unsupported, timeout, token):
    run = _ffi.RunV1()
    run.struct_size = ctypes.sizeof(_ffi.RunV1)
    run.now_utc_ms = _resolve_now(now)
    run.rng_seed = _resolve_seed(seed)
    run.utc_offset_min = int(utc_offset_min)
    run.fidelity = _code_for(_MODE_CODES, mode, "mode")
    run.profile = _code_for(_PROFILE_CODES, profile, "profile")
    run.dialect = _code_for(_DIALECT_CODES, dialect, "dialect")
    run.on_unsupported = _code_for(_ON_UNSUPPORTED_CODES, on_unsupported, "on_unsupported")
    if timeout is not None:
        if timeout <= 0:
            raise ValueError("timeout must be positive seconds")
        run.timeout_ms = max(1, int(timeout * 1000))
    if token is not None:
        run.cancel = token
    return run


def _new_cancel_token(err):
    """A fresh cancel token, or None when the dylib predates the API
    (the call then simply runs to completion on the main thread)."""
    if not _ffi._HAS_CANCEL:
        return None
    tok = _ffi.cancel_token_handle()
    rc = _ffi.lib.zlsx_cancel_token_new(ctypes.byref(tok), err, _ERR_BUF_LEN)
    if rc != _ffi.ZLSX_OK:
        raise ZlsxError(f"zlsx_cancel_token_new: {_decode_err(err)}")
    return tok


def _invoke_cancellable(invoke, token):
    """Run one FFI call on a worker thread and wait interruptibly.

    A Python signal handler cannot run while the main thread sits in a
    synchronous ctypes call, so the call moves off-thread; Ctrl-C
    triggers the token and keeps waiting — the engine observes it at
    its next §5.5 poll point and unwinds. Returns (rc, interrupted).
    """
    if token is None:
        return invoke(), False
    box = []

    def work():
        box.append(invoke())

    t = threading.Thread(target=work, daemon=True)
    t.start()
    interrupted = False
    while True:
        try:
            t.join(0.05)
            if not t.is_alive():
                break
        except KeyboardInterrupt:
            interrupted = True
            _ffi.lib.zlsx_cancel_token_trigger(token)
    if not box:
        raise ZlsxError("worker thread died without a status")
    return box[0], interrupted


def _decode_census(ptr, n) -> List[CensusEntry]:
    out = []
    for i in range(int(n)):
        e = ptr[i]
        plane = (
            _ffi.PLANE_NAMES[e.plane]
            if e.plane < len(_ffi.PLANE_NAMES)
            else f"plane_{e.plane}"
        )
        out.append(CensusEntry(plane=plane, sheet=e.sheet, row=e.row, col=e.col))
    return out


def _refusal_from_diag(diag) -> ZlsxRefusal:
    # ctypes returns a c_char array field as bytes cut at the first NUL.
    error_name = diag.error_name.decode("utf-8", errors="replace")
    # A refusal without a plane is the structural vocabulary (S3a) —
    # the diag carries a name and nothing else; a formula refusal always
    # names one of the fourteen planes.
    if diag.plane == _ffi.ZLSX_PLANE_NONE:
        return ZlsxRefusal(error_name)
    census = _decode_census(diag.census, diag.census_len)
    cells = [(e.sheet, e.row, e.col) for e in census if e.row > 0]
    return ZlsxFormulaRefusal(error_name, cells, census)


def _decode_resolved(cres, anchor=None) -> Resolved:
    dialect = None
    if cres.dialect != _ffi.ZLSX_DIALECT_NONE:
        dialect = "da" if cres.dialect == 0 else "legacy"
    return Resolved(
        now=cres.now_utc_ms,
        utc_offset_min=cres.utc_offset_min,
        seed=cres.rng_seed,
        mode="ieee" if cres.fidelity == 1 else "excel",
        profile="windows_1252",
        dialect=dialect,
        anchor=anchor,
    )


def _decode_report(rep, cancelled_late) -> RecalcReport:
    resolved = _decode_resolved(rep.resolved) if rep.resolved_present else None
    return RecalcReport(
        sheets_patched=rep.sheets_patched,
        cells_written=rep.cells_written,
        passes=rep.passes,
        non_converged_cells=rep.non_converged_cells,
        dynamic_passes=rep.dynamic_passes,
        kept_stale=bool(rep.kept_stale),
        calc_chain_removed=bool(rep.calc_chain_removed),
        census=_decode_census(rep.census, rep.census_len),
        census_truncated=bool(rep.census_truncated),
        retained_generations=rep.retained_generations,
        retained_bytes=rep.retained_bytes,
        durability_warning=bool(rep.durability_warning),
        durability_errno=rep.durability_errno,
        resolved=resolved,
        cancelled_late=cancelled_late,
    )


def _drive_recalc(symbol, invoke, token, timeout, report, diag, err):
    """The shared tail of every recalc-shaped call: worker thread,
    status mapping, and release-in-finally (the M9a2 contract)."""
    started = time.monotonic()
    rc, interrupted = _invoke_cancellable(invoke, token)
    elapsed = time.monotonic() - started
    try:
        if rc == _ffi.ZLSX_OK:
            late = interrupted or (timeout is not None and elapsed >= timeout)
            return _decode_report(report, late)
        if rc == _ffi.ZLSX_CANCELLED:
            # Observed before commit, by the engine's own contract.
            if interrupted:
                raise KeyboardInterrupt
            raise TimeoutError(
                f"{symbol}: cancellation observed before commit (timeout={timeout}s)"
            )
        if rc == _ffi.ZLSX_REFUSED:
            raise _refusal_from_diag(diag)
        raise ZlsxError(f"{symbol}: {_decode_err(err)}")
    finally:
        _ffi.lib.zlsx_recalc_report_release(ctypes.byref(report))
        _ffi.lib.zlsx_diag_release(ctypes.byref(diag))


def _fresh_report_and_diag():
    report = _ffi.RecalcReportV1()
    report.struct_size = ctypes.sizeof(_ffi.RecalcReportV1)
    diag = _ffi.DiagV1()
    diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
    return report, diag


def _path_as_ubyte(pbytes):
    buf = ctypes.create_string_buffer(pbytes, len(pbytes))
    return ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)), buf


def _numpy_of(x):
    """NumPy, when ``x`` is one of its arrays (or anything exposing the
    array interface); ``None`` otherwise — NumPy stays optional, and a
    plain sequence never imports it."""
    if hasattr(x, "__array_interface__") or hasattr(x, "__array_struct__"):
        import numpy as np

        return np
    return None


def _vector_buffer(name: str, vectors, dim: int, keep: list):
    """``vectors`` as ``(pointer, count)`` for the descriptor, the buffer
    parked in ``keep`` until the call returns. A NumPy array crosses
    without a Python float in between: ``np.require(…, float32, ("C",
    "A"))`` is the array itself when it already is contiguous and
    aligned, else one typed copy (in-house r1 S3C-PERF-103 — ``tolist``
    + a per-float loop cost +2 s / +400 MB on 20 000 × 384). Anything
    else goes through :func:`_flatten_vectors`."""
    np = _numpy_of(vectors)
    if np is None:
        flat = _flatten_vectors(name, vectors, dim)
        buf = (ctypes.c_float * max(len(flat), 1))(*flat)
        keep.append(buf)
        return ctypes.cast(buf, ctypes.POINTER(ctypes.c_float)), len(flat)
    # A masked slot is NumPy's spelling of "no value": it lands as 0,
    # a tombstoned row's bytes (in-house r2 S3C-REL-202).
    if np.ma.isMaskedArray(vectors):
        vectors = np.ma.filled(vectors, 0)
    arr = np.asarray(vectors)
    if arr.dtype.kind not in "iuf":
        raise TypeError(f"{name}: vector values must be numbers, not dtype {arr.dtype}")
    if arr.ndim not in (1, 2):
        raise ValueError(f"{name}: expected a 1-D or 2-D array, got shape {tuple(arr.shape)}")
    if arr.ndim == 2 and dim and arr.shape[1] != dim:
        raise ValueError(f"{name}: expected {dim} columns, got {arr.shape[1]}")
    # C-contiguous AND aligned (`ascontiguousarray` hands a misaligned
    # view back unchanged — in-house r2 S3C-REL-208); the array itself
    # when it already is, one typed copy otherwise. Values narrow as
    # they are: an overflow is `inf`, not a warning (S3C-DOC-204).
    # The cast's own IEEE flags are nobody's business: an overflow is
    # `inf`, an sNaN a NaN, a subnormal a subnormal — not a warning, not
    # a `FloatingPointError` under a caller's `np.seterr` (r4 B-REL-402).
    with np.errstate(all="ignore"):
        contiguous = np.require(arr, dtype=np.float32, requirements=("C", "A"))
    keep.append(contiguous)
    return contiguous.ctypes.data_as(ctypes.POINTER(ctypes.c_float)), int(contiguous.size)


def _hash_buffer(name: str, hashes, tomb: int, keep: list):
    """``hashes`` as ``(pointer, count)``; a NumPy integer array crosses
    as one contiguous ``uint64`` view or copy (a signed array is
    range-checked first), an object array or any sequence through
    :func:`_hash_values` (which maps ``None`` to the tombstone)."""
    np = _numpy_of(hashes)
    if np is not None:
        if np.ma.isMaskedArray(hashes):
            # A masked hash IS the tombstone: through the sequence path,
            # where None spells it (in-house r2 S3C-REL-202) — after the
            # plain path's shape and dtype rules, which the branch used
            # to skip (in-house r3 S3C-REL-301).
            data = np.ma.getdata(hashes)
            if data.ndim != 1:
                raise ValueError(f"{name}: expected a 1-D array, got shape {tuple(data.shape)}")
            if data.dtype.kind not in "iuO":
                raise TypeError(f"{name}: hashes must be integers or None, not dtype {data.dtype}")
            mask = np.ma.getmaskarray(hashes).tolist()
            hashes = [None if m else v for v, m in zip(data.tolist(), mask)]
        else:
            arr = np.asarray(hashes)
            if arr.ndim != 1:
                raise ValueError(f"{name}: expected a 1-D array, got shape {tuple(arr.shape)}")
            if arr.dtype.kind in "iu":
                if arr.dtype.kind == "i" and arr.size and int(arr.min()) < 0:
                    raise ValueError(f"{name}: every hash must be in [0, 2**64)")
                contiguous = np.require(arr, dtype=np.uint64, requirements=("C", "A"))
                keep.append(contiguous)
                return contiguous.ctypes.data_as(ctypes.POINTER(ctypes.c_uint64)), int(contiguous.size)
            if arr.dtype.kind != "O":
                raise TypeError(f"{name}: hashes must be integers or None, not dtype {arr.dtype}")
            hashes = arr.tolist()
    values = _hash_values(name, hashes, tomb)
    buf = (ctypes.c_uint64 * max(len(values), 1))(*values)
    keep.append(buf)
    return ctypes.cast(buf, ctypes.POINTER(ctypes.c_uint64)), len(values)


def _flatten_vectors(name: str, vectors, dim: int) -> list[float]:
    """``vectors`` as one row-major float list: a sequence of rows or a
    flat sequence of numbers (a NumPy array takes the zero-copy path in
    :func:`_vector_buffer`). A ragged row, a wrong width or a bool is
    refused here, where the message can name the coverage; the row
    COUNT is the C side's to judge against the range
    (``InvalidEmbeddingInput``)."""
    import numbers

    if isinstance(vectors, (str, bytes)):
        raise TypeError(f"{name}: expected a sequence of numbers, not {type(vectors).__name__}")
    items = list(vectors)
    rows = items
    if items and not isinstance(items[0], numbers.Real):
        rows = []
        for r, row in enumerate(items):
            if isinstance(row, (str, bytes)):
                raise TypeError(f"{name}: row {r} is not a sequence of numbers")
            row_l = list(row)
            # dim 0 is the C side's to refuse (InvalidEmbeddingInput),
            # not a width to check rows against.
            if dim and len(row_l) != dim:
                raise ValueError(f"{name}: row {r} has {len(row_l)} values, expected {dim}")
            rows.extend(row_l)
    out: list[float] = []
    for x in rows:
        if isinstance(x, bool) or not isinstance(x, numbers.Real):
            raise TypeError(f"{name}: vector values must be numbers, not {type(x).__name__}")
        out.append(float(x))
    return out


def _hash_values(name: str, hashes, tomb: int) -> list[int]:
    """``hashes`` as one uint64 per row; ``None`` is the tombstone."""
    import operator

    if isinstance(hashes, (str, bytes)):
        raise TypeError(f"{name}: expected a sequence of ints, not {type(hashes).__name__}")
    out: list[int] = []
    for r, h in enumerate(hashes):
        if h is None:
            out.append(tomb)
            continue
        if isinstance(h, bool):
            raise TypeError(f"{name}: row {r} must be an int or None, not bool")
        v = operator.index(h)
        if v < 0 or v > 0xFFFF_FFFF_FFFF_FFFF:
            raise ValueError(f"{name}: row {r} must be in [0, 2**64), got {h!r}")
        out.append(v)
    return out


class Editor:
    """Open an existing xlsx; append rows, set cells, insert / delete
    rows and columns, add / rename / delete sheets, rename table
    columns, read the pivot graph; save.

    Cell types are ``None`` / ``bool`` / ``int`` / ``float`` / ``str``.
    Every mutation is staged in memory and applied atomically on
    :meth:`save` (or :meth:`save_to_buffer`); untouched parts are
    byte-preserved. A structural edit carries every cross-part
    rewriter the Zig editor has (formulas in every dialect, defined
    names, hyperlinks, DV / CF, merges, panes, autoFilter, tables,
    drawings, comments, ``<xm:f>`` extensions, chart ``<c:f>`` series
    formulas, pivot locations and sources), and refuses with a
    :class:`ZlsxRefusal` where it cannot keep the workbook consistent
    (libzlsx 0.9.0+).

    Use as a context manager so the underlying handle is dropped
    deterministically::

        with zlsx.edit("report.xlsx") as ed:
            ed.append_rows(0, [["Carol", 9.5], ["Dave", 7.0]])
            ed.save("report.xlsx")          # overwrite in place

    Single-disk archives only; ZIP64 / multi-disk / encrypted /
    data-descriptor archives are refused at open. Requires
    libzlsx 0.2.7+."""

    def __init__(self, path: Union[str, Path]):
        if not _ffi._HAS_EDITOR:
            raise RuntimeError(
                "loaded libzlsx does not expose Editor (requires 0.2.7+); "
                "upgrade libzlsx"
            )
        self._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        encoded_path = str(path).encode("utf-8")
        self._handle = _ffi.lib.zlsx_editor_open(encoded_path, self._err, _ERR_BUF_LEN)
        if not self._handle:
            raise ZlsxError(f"zlsx_editor_open: {_decode_err(self._err)}")

    def append_rows(self, sheet_idx: int, rows) -> None:
        """Buffer ``rows`` for append on ``sheet_idx``. Each row is
        an iterable of ``None | bool | int | float | str``. Rows
        are applied at :meth:`save` time, not now; multiple
        ``append_rows`` calls accumulate in order.

        Rows are streamed through the underlying editor one at a
        time, so a generator / DB cursor / CSV iterator can be
        passed without first materialising into a list. Mid-batch
        failure (a Python type error on row N+1, or an FFI rejection
        like ``IntegerExceedsExcelPrecision``) leaves any already-
        buffered rows in the editor — there's no rollback. Save
        only after the whole batch succeeded if you need
        all-or-nothing semantics."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        for row in rows:
            cells_list = list(row)
            n = len(cells_list)
            cells_arg = None
            keepers = []
            if n > 0:
                cell_array = (_ffi.Cell * n)()
                for i, v in enumerate(cells_list):
                    cell, keeper = _py_value_to_cell(v)
                    cell_array[i] = cell
                    if keeper is not None:
                        keepers.append(keeper)
                cells_arg = ctypes.cast(cell_array, _ffi.cell_ptr)
            # Empty rows (n == 0) are forwarded — the native editor
            # emits `<row r="N"></row>` for them, which callers use
            # as visual gaps between data blocks.
            rc = _ffi.lib.zlsx_editor_append_row(
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                cells_arg,
                n,
                self._err,
                _ERR_BUF_LEN,
            )
            del keepers
            if rc != 0:
                raise ZlsxError(
                    f"zlsx_editor_append_row: {_decode_err(self._err)}"
                )

    def set_cell(self, sheet_idx: int, row: int, col: int, value) -> None:
        """Replace or insert a single cell on ``sheet_idx`` at
        (``row``, ``col``). ``row`` is 1-based; ``col`` is 0-based
        (A=0, B=1, …). ``value`` follows the same Python → cell
        type mapping as :meth:`append_rows`:

        * ``None`` → empty
        * ``True``/``False`` → boolean
        * ``int`` (within ±2⁵³) → integer
        * ``float`` → number
        * ``str`` → inline-string (no SST dedup; iter-cm-2b)

        Errors propagate as :class:`ZlsxError`. Notable typed errors
        bubble up by name:

        * ``SetCellSourceCellHasMetadata`` — the source cell carries
          ``s="N"`` styles or non-canonical body (formulas,
          phonetic hints, extension blocks). The replacement is
          canonical; preserve-and-merge is iter-cm-2e.
        * ``SheetHasUnsavedAppends`` — :meth:`append_rows` was
          called on the same sheet first; mixing append and
          mutate isn't supported.
        """
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EDITOR_SET_CELL:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_set_cell "
                "(requires 0.2.9+); upgrade libzlsx"
            )
        cell, keeper = _py_value_to_cell(value)
        cell_ref = _ffi.Cell.from_buffer_copy(bytes(cell))
        rc = _ffi.lib.zlsx_editor_set_cell(
            self._handle,
            self._u32("sheet_idx", sheet_idx),
            self._u32("row", row),
            self._u32("col", col),
            ctypes.byref(cell_ref),
            self._err,
            _ERR_BUF_LEN,
        )
        del keeper  # keep alive until after the FFI call
        if rc != 0:
            raise ZlsxError(f"zlsx_editor_set_cell: {_decode_err(self._err)}")

    def set_cells(self, sheet_idx: int, edits) -> None:
        """Bulk variant of :meth:`set_cell`. ``edits`` is an
        iterable of ``(row, col, value)`` tuples. Applied in source
        order; later edits see the byte offsets produced by earlier
        ones, same as calling :meth:`set_cell` N times. Mid-batch
        failure leaves the editor with the successful prefix
        applied — there's no rollback."""
        for edit in edits:
            row, col, value = edit
            self.set_cell(sheet_idx, row, col, value)

    # ── Structural edits (S3a) ────────────────────────────────────

    def _require_structural(self, symbol: str) -> None:
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_STRUCTURAL_EDITS:
            raise RuntimeError(
                f"loaded libzlsx does not expose {symbol} "
                "(requires 0.9.0+); upgrade libzlsx"
            )

    @staticmethod
    def _u32(name: str, value) -> int:
        """Bound an index before ctypes narrows it: ``c_uint32`` wraps
        modulo 2³², so ``2**32`` would reach the C side as 0 and edit
        sheet 0 / row 0 unchecked (Codex #207 r1 REL-101). Integers
        only — ``operator.index``, so ``0.9`` and ``"2"`` are
        ``TypeError``, never truncated (r3 REL-301); ``bool`` is refused
        too, an index is not a flag."""
        import operator

        if isinstance(value, bool):
            raise TypeError(f"{name} must be an integer, not bool")
        v = operator.index(value)
        if v < 0 or v > 0xFFFFFFFF:
            raise ValueError(f"{name} must be in [0, 4294967295], got {value!r}")
        return v

    def _structural_call(self, symbol: str, fn, *args) -> None:
        """One zlsx_status_v1 call: ZLSX_REFUSED raises the typed
        :class:`ZlsxRefusal` from the diag, any other failure a
        :class:`ZlsxError` named after the error."""
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = fn(*args, ctypes.byref(diag), self._err, _ERR_BUF_LEN)
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"{symbol}: {_decode_err(self._err)}")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))

    def insert_row(self, sheet_idx: int, before_row: int) -> None:
        """Insert a blank row before ``before_row`` (1-based) on
        ``sheet_idx``; every row at or below it shifts down by one and
        every reference the rewriters know moves in step (a hosted
        pivot's output rectangle and a cache's source range included;
        a cache whose source content changes is rebuilt during the edit
        and committed by :meth:`save`).

        Refusals (:class:`ZlsxRefusal`, ``error_name``):

        * ``RowEditUnsafeForSheet`` — the edit lands inside a hosted
          pivot's footprint or on a host sheet a pivot also reads
          from, would collapse a table or delete its header row, or a
          carrier the scan cannot read is in the way (an ``<xm:f>``
          extension formula, a chart ``<c:f>`` series formula, a chart
          part carrying a DTD or a ``<`` inside an attribute value — the
          same carriers refuse a rename or
          delete with their own names, ``MalformedExtensionXml`` /
          ``MalformedChartXml``).

        * ``RowEditExceedsMaxRow`` — a cell would be pushed past row
          1048576; ``SplitPaneNotSupported`` / ``MalformedPaneSplit``
          — a split pane the rewriter does not shift; the carrier
          verdicts ``MalformedSheetXml``, ``MalformedDrawingXml`` (a
          drawing part the archive cannot decompress, a sheet drawing
          reference the strict anchors read cannot follow — malformed,
          duplicate, dangling, absent — one binding the spreadsheetDrawing
          namespace under a name the anchor walk cannot spell, a DTD, a
          ``<`` inside an attribute value (not well-formed XML), or an
          anchor it cannot read whole — no close, a corner absent or
          unparseable, two corner blocks that overlap: the strict read's
          verdicts on the anchors both walk, refused before the first
          mutation),
          ``MalformedVmlDrawing``, ``MalformedCommentsXml``,
          ``MalformedTableXml``, ``DrawingCoordinateOverflow``,
          ``VmlCoordinateOverflow``, ``TableCoordinateOverflow`` — a part
          the walkers cannot read (or materialise) or move. The full
          list is §10 of ``docs/plans/c-abi-status-v1.md``; a generic
          ``MalformedXml`` from a rewriter's consistency guard stays a
          plain :class:`ZlsxError`.

        Errors (:class:`ZlsxError`): ``SheetIndexOutOfRange``,
        ``RowIndexOutOfRange`` (0 or past 1048576), and
        ``RowEditRequiresCleanSheet`` — the sheet has unsaved
        :meth:`set_cell` / :meth:`set_cell_style` / :meth:`append_rows`
        writes; save first.
        Indices outside ``[0, 2**32)`` raise ``ValueError`` before the
        call."""
        self._require_structural("zlsx_editor_insert_row")
        self._structural_call(
            "zlsx_editor_insert_row", _ffi.lib.zlsx_editor_insert_row,
            self._handle, self._u32("sheet_idx", sheet_idx), self._u32("before_row", before_row),
        )

    def delete_row(self, sheet_idx: int, row: int) -> None:
        """Delete row ``row`` (1-based) on ``sheet_idx``; rows below it
        shift up by one. Same rewrite coverage and refusal contract as
        :meth:`insert_row`."""
        self._require_structural("zlsx_editor_delete_row")
        self._structural_call(
            "zlsx_editor_delete_row", _ffi.lib.zlsx_editor_delete_row,
            self._handle, self._u32("sheet_idx", sheet_idx), self._u32("row", row),
        )

    def insert_column(self, sheet_idx: int, before_col: int) -> None:
        """Insert a blank column before ``before_col`` (0-based, A = 0 —
        the same spelling as :meth:`set_cell`) on ``sheet_idx``. Same
        rewrite coverage as :meth:`insert_row`; refuses with
        ``ColEditUnsafeForSheet``, errors with ``ColumnIndexOutOfRange``
        / ``ColEditRequiresCleanSheet``."""
        self._require_structural("zlsx_editor_insert_column")
        self._structural_call(
            "zlsx_editor_insert_column", _ffi.lib.zlsx_editor_insert_column,
            self._handle, self._u32("sheet_idx", sheet_idx), self._u32("before_col", before_col),
        )

    def delete_column(self, sheet_idx: int, col: int) -> None:
        """Delete column ``col`` (0-based, A = 0) on ``sheet_idx``."""
        self._require_structural("zlsx_editor_delete_column")
        self._structural_call(
            "zlsx_editor_delete_column", _ffi.lib.zlsx_editor_delete_column,
            self._handle, self._u32("sheet_idx", sheet_idx), self._u32("col", col),
        )

    def add_sheet(self, name: str) -> int:
        """Append an empty sheet named ``name`` and return its index.
        The name is judged by the writer's rules (31 scalars, none of
        ``:\\/?*[]``, not ``History``; ``InvalidSheetName`` as a
        :class:`ZlsxError`) and against every existing name, ASCII
        case-insensitively (``DuplicateSheetName`` as a
        :class:`ZlsxRefusal`)."""
        self._require_structural("zlsx_editor_add_sheet")
        raw = name.encode("utf-8")
        buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\0")
        out_idx = ctypes.c_uint32(_ffi.ZLSX_NO_SHEET_IDX)
        self._structural_call(
            "zlsx_editor_add_sheet", _ffi.lib.zlsx_editor_add_sheet,
            self._handle, buf, len(raw), ctypes.byref(out_idx),
        )
        return int(out_idx.value)

    def rename_sheet(self, sheet_idx: int, name: str) -> None:
        """Rename sheet ``sheet_idx``; cross-sheet references
        (``'Old'!A1``, defined names, hyperlink locations, DV / CF,
        ``<xm:f>`` extensions, chart ``<c:f>`` series formulas) follow. A pivot cache whose source is
        spelled by sheet name (``worksheetSource@sheet``) does **not**
        — the spelling goes stale and :meth:`pivots` reports it as
        ``"resolved": null`` (a Zig-editor hole this row inherits, listed
        in ``docs/plans/surface-matrix.md`` footnote ¹⁹). Same name
        rules as :meth:`add_sheet`."""
        self._require_structural("zlsx_editor_rename_sheet")
        raw = name.encode("utf-8")
        buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\0")
        self._structural_call(
            "zlsx_editor_rename_sheet", _ffi.lib.zlsx_editor_rename_sheet,
            self._handle, self._u32("sheet_idx", sheet_idx), buf, len(raw),
        )

    def delete_sheet(self, sheet_idx: int) -> None:
        """Delete sheet ``sheet_idx``. Refuses the last sheet
        (``CannotDeleteLastSheet``); references into the deleted sheet
        collapse to ``#REF!``; every index above it shifts down by one.
        A pivot cache that read the deleted sheet by name keeps the
        stale spelling (see :meth:`rename_sheet`).
        Needs a clean editor — no unsaved cell writes, cell styles or
        appended rows on any sheet (``SheetDeleteRequiresCleanState``, a
        :class:`ZlsxError`: save first)."""
        self._require_structural("zlsx_editor_delete_sheet")
        self._structural_call(
            "zlsx_editor_delete_sheet", _ffi.lib.zlsx_editor_delete_sheet,
            self._handle, self._u32("sheet_idx", sheet_idx),
        )

    def rename_table_column(self, table: str, old_name: str, new_name: str) -> None:
        """Rename column ``old_name`` of the named table ``table`` to
        ``new_name``: the ``<tableColumn>``, the table's own formulas,
        every structured reference workbook-wide (``Table1[Old]``, bare
        ``[Old]`` / ``[@Old]`` inside the table), defined names,
        hyperlink locations, DV / CF and the header cell's text.
        A table or column the workbook does not have is a selector,
        like a sheet index — ``TableNotFound`` / ``TableColumnNotFound``
        raise :class:`ZlsxError`, as does ``InvalidTableColumnName``; a
        name another column holds is the workbook's —
        ``TableColumnNameInUse`` raises :class:`ZlsxRefusal`."""
        self._require_structural("zlsx_editor_rename_table_column")
        parts = [table.encode("utf-8"), old_name.encode("utf-8"), new_name.encode("utf-8")]
        bufs = [(ctypes.c_ubyte * max(len(p), 1)).from_buffer_copy(p or b"\0") for p in parts]
        self._structural_call(
            "zlsx_editor_rename_table_column", _ffi.lib.zlsx_editor_rename_table_column,
            self._handle,
            bufs[0], len(parts[0]), bufs[1], len(parts[1]), bufs[2], len(parts[2]),
        )

    # ── Pivot tables (S6, the typed read) ─────────────────────────

    def pivots(self) -> list[dict]:
        """The pivot graph as ``zlsx pivots`` reports it: one
        ``{"kind": "pivot", …}`` record per pivot table in host-sheet
        order (``sheet``, ``sheet_idx``, ``name``, ``part``,
        ``location``, ``rows``, ``cols``, ``pages``, ``values``,
        ``data_caption``, ``grand_totals``, ``style``, ``cache``), then
        one ``{"kind": "pivot_cache", "cache": {…}}`` record per cache
        no table reads — the shape frozen at the S6 gate, parsed from
        the same NDJSON bytes the CLI prints. Read over the editor's
        current workbook state: structural edits (rows, columns,
        sheets, table columns) are visible immediately; staged
        :meth:`set_cell` / :meth:`set_cell_style` / :meth:`append_rows`
        writes reach the pivot graph at :meth:`save`, where a cache
        whose source they change
        is rebuilt or marked — save, then read, to see them. ``[]``
        for a workbook without pivots. A graph that cannot be read whole raises
        :class:`ZlsxRefusal` (``MalformedPivotXml``) rather than a
        partial inventory."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_PIVOTS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_pivots_ndjson "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        import json

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = _ffi.lib.zlsx_editor_pivots_ndjson(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"zlsx_editor_pivots_ndjson: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    # ── S3b typed reads: defined names, conditional formats ───────

    def defined_names(self) -> list[dict]:
        """The workbook's defined names as ``zlsx defined-names``
        reports them: one ``{"kind": "defined_name", …}`` record per
        ``<definedName>`` of ``xl/workbook.xml`` in document order
        (``name``, ``scope``, ``sheet``, ``sheet_idx``, ``body``,
        ``hidden``), parsed from the same NDJSON bytes the CLI prints
        (docs/cli.md, "defined-names"). ``body`` is the formula text
        as authored — nothing resolved or rewritten; hidden names are
        streamed, not suppressed. Read over the editor's current
        workbook state: structural edits and the name sweeps they
        carry (a sheet rename rewriting the bodies) are visible
        immediately. ``[]`` for a workbook without defined names. An
        inventory that cannot be served faithfully — a carrier that
        does not decode, malformed UTF-8, a body with embedded markup
        — raises :class:`ZlsxRefusal` (``MalformedWorkbookXml``)
        rather than return a record that lies."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_DEFINED_NAMES:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_defined_names_ndjson "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        import json

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = _ffi.lib.zlsx_editor_defined_names_ndjson(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"zlsx_editor_defined_names_ndjson: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    def conditional_formats(self) -> list[dict]:
        """The workbook's conditional-format rules as
        ``zlsx conditional-formats`` reports them: one
        ``{"kind": "conditional_format", …}`` record per ``<cfRule>``
        — sheets in workbook order, rules in sheet-document order —
        parsed from the same NDJSON bytes the CLI prints (docs/cli.md,
        "conditional-formats"). Each record is the rule envelope
        (``sheet``, ``sheet_idx``, ``sqref``, ``rule_type``,
        ``formulas``, ``dxf_id``, ``priority``), not the visual
        payload: ``<colorScale>`` / ``<dataBar>`` / ``<iconSet>``
        bodies and the ``<dxfs>`` styles stay in their parts. Read
        over the editor's current parts: structural edits and the
        DV/CF sweeps they carry are visible immediately; staged cell
        writes never touch the rule machinery. ``[]`` for a workbook
        without conditional formatting. An inventory that cannot be
        served faithfully raises :class:`ZlsxRefusal`
        (``MalformedWorkbookXml`` for a sheet list the strict workbook
        read cannot prove, ``MalformedSheetXml`` for a sheet part the
        strict walk cannot) rather than return a record that lies. An
        archive past the decompression caps fails at open."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_CONDITIONAL_FORMATS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_conditional_formats_ndjson "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        import json

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = _ffi.lib.zlsx_editor_conditional_formats_ndjson(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"zlsx_editor_conditional_formats_ndjson: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    def anchors(self) -> list[dict]:
        """The workbook's anchored images and charts as ``zlsx anchors``
        reports them: one ``{"kind": "image_anchor", …}`` record per
        anchored image and one ``{"kind": "chart_anchor", …}`` record
        per anchored chart — sheets in workbook order, a sheet's images
        before its charts, each class in drawing-document order —
        parsed from the same NDJSON bytes the CLI prints (docs/cli.md,
        "anchors"). Each record is the anchor geometry (``anchor`` in
        ``two_cell`` / ``one_cell`` / ``absolute``, ``from`` / ``to``
        1-based with EMU offsets, ``absolute`` ``{x, y, cx, cy}`` in
        EMUs) and where the payload lives (``part``; an image's
        ``bytes`` count; a chart's ``chart_type`` and entity-decoded
        ``series_refs``), never the payload: image bytes and chart XML
        stay in their parts. Read over the editor's current parts:
        structural edits and the drawing sweeps they carry (a row
        insert moving an anchor, a rename renaming ``sheet``, a chart's
        ``series_refs`` respelled by the chart ``<c:f>`` sweep — a new
        sheet name after a rename, shifted rows after an insert on the
        sheet they name) are visible immediately; staged cell writes
        never touch a drawing. Drawings are walked under every prefix
        bound to the spreadsheetDrawing namespace — the canonical
        ``xdr:``, any other, and the DEFAULT namespace (openpyxl's
        ``<wsDr xmlns="…"><oneCellAnchor>`` spelling) — the same
        resolution the row / column sweep moves anchors under. ``[]``
        for a workbook without anchored objects. An inventory that
        cannot be served faithfully raises
        :class:`ZlsxRefusal` (``MalformedWorkbookXml`` for a sheet list
        the strict workbook read cannot prove, ``MalformedDrawingXml``
        for a drawing graph the strict walk cannot read whole — a
        spreadsheetDrawing binding under a name it cannot spell, a part
        carrying a ``<!DOCTYPE`` or a ``<`` inside an attribute value
        included — ``DrawingOnUnlistedSheet``
        for an anchor on a
        worksheet part the workbook does not list) rather than return a
        record that lies or a list with a hole. An archive past the
        decompression caps fails at open."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_ANCHORS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_anchors_ndjson "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        import json

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = _ffi.lib.zlsx_editor_anchors_ndjson(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"zlsx_editor_anchors_ndjson: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    def sheet_props(self) -> list[dict]:
        """Every sheet's panes and extent as ``zlsx sheet-props`` reports
        them: one ``{"kind": "sheet_props", …}`` record per workbook
        sheet, workbook order, parsed from the same NDJSON bytes the
        CLI prints (docs/cli.md, "sheet-props"). Each record is the
        sheet's ``<dimension ref>`` as authored (``None`` when the
        element or the attribute is absent) and the ``<pane>`` of its
        FIRST ``<sheetView>`` as authored (``None`` when there is
        none): ``x_split`` / ``y_split`` / ``top_left_cell`` /
        ``active_pane`` / ``state``, each ``None`` when the source
        omits it, no schema default applied, split panes reported as
        written (the lenient Zig ``Worksheet.freezePane`` narrows to
        frozen panes; this read does not). Later ``<sheetView>``
        elements keep their own panes in the part. Read over the
        editor's current parts: structural edits and the sheet sweeps
        they carry (a rename renaming ``sheet``, a row insert growing
        ``dimension`` and moving a frozen pane's split and
        ``top_left_cell``) are visible immediately; staged cell writes
        never touch the extent or the views. An inventory that cannot
        be served faithfully raises :class:`ZlsxRefusal`
        (``MalformedWorkbookXml`` for a sheet list the strict workbook
        read cannot prove, ``MalformedSheetXml`` for a sheet part the
        strict walk cannot prove a pane / extent for — a second
        ``<dimension>`` / ``<sheetViews>`` / first-view ``<pane>``, a
        duplicate attribute on that machinery, an MCE construct at a
        recognized slot, a carrier that does not decode) rather than
        return a record that lies or a list with a hole. An archive
        past the decompression caps fails at open."""
        return self._ndjson_read("zlsx_editor_sheet_props_ndjson")

    def calc_props(self) -> dict:
        """The workbook's calculation properties as ``zlsx calc-props``
        reports them: the ONE ``{"kind": "calc_props", …}`` record of
        ``xl/workbook.xml``'s ``<calcPr>``, parsed from the same NDJSON
        bytes the CLI prints (docs/cli.md, "calc-props") — ``calc_id``
        / ``full_calc_on_load`` / ``iterate`` / ``iterate_count`` /
        ``iterate_delta`` as authored, every field ``None`` when the
        element or the attribute is absent (a workbook without
        ``<calcPr>`` is a record of ``None``\\ s, the
        :meth:`doc_props` convention). Read over the editor's current
        parts: :meth:`mark_recalc_on_load` and a recalc that lands set
        ``fullCalcOnLoad="1"`` in place, visible immediately; staged
        cell writes never touch the element. A slot the read cannot
        report faithfully raises :class:`ZlsxRefusal`
        (``MalformedWorkbookXml``: two ``<calcPr>`` at the slot, one an
        MCE branch could project there, a duplicate attribute, a
        carrier that does not decode — and a ``<sheets>`` list the
        same strict walk cannot prove)."""
        records = self._ndjson_read("zlsx_editor_calc_props_ndjson")
        # The writer always emits exactly one line; anything else is a
        # library the binding does not know.
        if len(records) != 1:
            raise ZlsxError(
                f"zlsx_editor_calc_props_ndjson: expected one record, got {len(records)}"
            )
        return records[0]

    def _ndjson_read(self, symbol: str) -> list[dict]:
        """The S3b slice-9 buffer contract for the pair of exports the
        ``_HAS_SHEET_PROPS`` probe covers: one call, the records parsed
        one JSON object per line, the buffer and the diag released on
        every path."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_SHEET_PROPS:
            raise RuntimeError(
                "loaded libzlsx does not expose the sheet-props / calc-props "
                f"pair ({symbol}) (requires 0.9.0+); upgrade libzlsx"
            )
        import json

        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = getattr(_ffi.lib, symbol)(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"{symbol}: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    _EMB_COVERAGE_KEYS = frozenset(
        {"id", "sheet", "range", "column", "vectors", "hashes", "include_formulas"}
    )
    # `recovery=` → the flags word: the record in its two invisible
    # carriers only, or also in the hidden `zlsxRecovery` sheet.
    _EMB_RECOVERY_MODES = {
        "invisible": 0,
        "in_cells": _ffi.ZLSX_EMB_WRITE_RECOVERY_IN_CELLS,
    }

    def set_embeddings(
        self,
        model: str,
        dim: int,
        coverages: Sequence[dict],
        *,
        dtype: str = "f32",
        recovery: str = "invisible",
    ) -> None:
        """Write the workbook's embedding set — ``Workbook.setEmbeddings``
        on the editor handle: the index, a vec / hashes part per
        coverage, the workbook→index relationship and the recovery
        record in its two invisible carriers (a hidden defined name and
        ``docProps/custom.xml``). Replaces any previous set; staged in
        memory, committed by :meth:`save` / :meth:`save_to_buffer`; read
        back with :func:`embeddings` (``present``).

        ``recovery`` picks where the recovery record rides
        (``Workbook.setEmbeddingsOpts``): ``"invisible"`` (the default)
        is the two carriers above, which no user sees and an Apple
        Numbers export erases — a Numbers export then reads ``absent``;
        ``"in_cells"`` also writes it into a hidden sheet named
        ``zlsxRecovery`` (Excel's *Hide*; ``Book.sheet_state`` reads
        ``"hidden"``), the one carrier Numbers keeps, so that export
        reads ``stripped`` with ``carrier == "cell_data"`` and the
        provenance intact — at the cost of a sheet the user can reveal
        (the two cannot be had together). The sheet is appended after
        the last one and the editor's indices count it: the next
        :meth:`add_sheet` returns one more, :meth:`set_cell` addresses
        it. The write stages the sheet's ``A1`` as a cell edit, so a
        structural delete in the same session (:meth:`delete_sheet`,
        :meth:`strip_embeddings`) refuses ``SheetDeleteRequiresCleanState``
        until a save. ``"in_cells"`` governs the sheet's CREATION: a
        workbook already carrying it (an earlier ``"in_cells"`` write)
        has its cell refreshed by every later write, whatever
        ``recovery`` says. Every write, whatever ``recovery`` says,
        first scrubs the previous record from the shared-string table
        and — when the sheet or an orphaned worksheet part is there —
        from the worksheet parts, so the record is one generation in
        every carrier; :meth:`strip_embeddings` removes the sheet. That
        scrub reads the shared-string table once per write (a read the
        default write's save does not otherwise make) and blanks a stale
        record's table entry in place, so a user cell that shared that
        entry reads empty afterwards. The
        name is reserved: a sheet spelled so, however cased, IS the
        carrier and its ``A1`` is written. Requires libzlsx 0.9.0+ as the
        write itself does (0.9.0 ships both).

        Each coverage is a dict::

            {"id": "title",           # 1–63 of [A-Za-z0-9_-]
             "sheet": 0,              # sheet index, 0-based
             "range": "A2:A100",      # the covered rows, A1 form
             "column": "A",           # the embedded column, inside the range
             "vectors": rows_x_dim,   # float32: a NumPy array (2-D or flat),
                                      #   a sequence of rows, or a flat sequence
             "hashes": [...],         # one int in [0, 2**64) per row;
                                      #   None = no vector (tombstone)
             "include_formulas": False}   # optional

        ``vectors`` is the ``(rows, dim)`` float32 matrix
        :meth:`Embeddings.vectors` returns and ``hashes`` the per-row
        content hashes :meth:`Embeddings.hashes` returns (``None`` is
        the tombstone :meth:`Embeddings.valid_mask` reads), so
        read → re-embed → write round-trips on one shape. A NumPy
        array crosses as one contiguous, aligned float32 / uint64 buffer
        (the array itself when it already is one, else a typed copy —
        never a Python float per value); a sequence is converted value
        by value. Values narrow to float32 as they are — a float64 past
        its range lands as ``inf`` without a warning, and ``NaN``
        quantizes to 0 under int8 — and ``2**64 - 1`` IS the tombstone,
        written as such. A masked array's masked slots are "no value":
        a masked hash is the tombstone, a masked vector value is 0.
        ``dtype`` is ``"f32"`` or ``"int8-sym-per-vec"`` (quantized in
        the library, one float32 scale per row); the other names
        :attr:`Embeddings.dtype` can report have no writer
        (``UnsupportedDtype``). The recovery record rides in a hidden
        defined name and ``docProps/custom.xml``: the ``_zlsxRecoveryN``
        names are staged with the plan and appear in
        :meth:`defined_names` (hidden) only after a save; the record's
        ceiling of 16 × 200 bytes bounds the set — roughly eighty
        coverages at typical ids, or a ~3 KB model name
        (``EmbeddingExceedsArchiveLimit``, before anything is written).

        Statements about the call raise a plain :class:`ZlsxError`
        named after the cause, each before the first part is written:
        ``InvalidEmbeddingInput`` (no coverage, ``dim`` 0, a vector or
        hash count that disagrees with the range), ``InvalidDtype`` /
        ``UnsupportedDtype``, ``SheetIndexOutOfRange``,
        ``InvalidCoverageId``, ``InvalidRange`` (the range, or a column
        outside it), ``DuplicateCoverageId``, ``CoverageOverlap``,
        ``InvalidXmlByte`` (a C0 control byte in ``model``); when the
        cells carrier is written, ``SheetHasUnsavedAppends`` (the
        ``zlsxRecovery`` sheet holds staged :meth:`append_rows` — save
        first) and ``StructuralEditIncomplete`` (the editor holds a torn
        structural edit and the sheet would have to be created — close
        it). A workbook
        the set cannot land in refuses with a :class:`ZlsxRefusal`
        (``error_name``): ``MissingWorkbookRels`` /
        ``MalformedWorkbookRels`` (no ``xl/_rels/workbook.xml.rels`` — or
        no ``_rels/.rels`` close tag when ``docProps/custom.xml`` has to
        be created — to register a relationship in; checked before the
        first write), ``IdSpaceExhausted`` (a rels ``rId`` — for the
        hidden sheet, the one after the write's own relationship's — or
        custom property ``pid`` space, or, when the sheet is created,
        the ``sheetId`` or worksheet part-number space, already at
        ``2**32 - 1``; checked before the first write),
        ``MissingRelationship`` (a sheet whose part
        the workbook does not reach), ``MissingWorkbookPart`` /
        ``SheetCountMismatch`` (no ``xl/workbook.xml``, or one whose
        ``</sheets>`` the typed parser reads elsewhere than the splice,
        so the hidden sheet's add could not land; checked before the
        first write), ``MissingContentTypes`` / ``MalformedContentTypes``
        (no ``[Content_Types].xml``, or one without ``</Types>``, when
        this write adds a part — a coverage new to the archive, a first
        index, an absent ``docProps/custom.xml``, the hidden sheet;
        checked before the first write), ``MalformedSharedStringsXml`` /
        ``MalformedSheetXml`` (a shared-string table or, with the sheet
        present or an orphaned or unresolvable worksheet part in the
        archive, a worksheet part the scrub would read and the store
        cannot serve; checked before the first write),
        ``EmbeddingExceedsArchiveLimit``
        (a part past the 512 MiB read cap — sized from the inputs before
        a vector is read — or the recovery record past its ceiling),
        ``MalformedWorkbookXml`` (an ``xl/workbook.xml`` the open admits
        but the strip of the previous record's chunk names cannot walk;
        judged before the first write). A refusal that fires after the
        first part is written (an allocation failure, an index past the
        cap, an existing ``docProps/custom.xml`` the carrier cannot patch)
        leaves the staged set partially replaced: close the editor
        without saving. A save after this write re-emits the workbook's
        ``<definedNames>`` block: every existing name keeps ``name``,
        ``localSheetId`` and ``hidden`` only — its other attributes
        (``comment``, ``description``, ``function``, ``vbProcedure``, …)
        are dropped, as after any staged defined-name edit
        (pre-existing, recorded). The recalc transactions —
        :meth:`mark_recalc_on_load` then :meth:`save`,
        :meth:`save_with_recalc`, :meth:`recalculate` — rebuild their
        candidate from the archive as opened and cannot carry this
        write, so after it they raise :class:`ZlsxRefusal`
        ``RecalcRequiresReopen`` (the recalc-transaction guard; the same
        verdict after :meth:`add_sheet`, under either recovery): call
        them before it, or save and re-open. Shapes are checked here first
        — a ``TypeError`` for a non-dict coverage, a non-string id /
        range / column, a bool where a number belongs, a non-numeric
        array, a non-string ``recovery``; a ``ValueError`` for an unknown
        or missing key, a ragged matrix, a hash outside ``[0, 2**64)``,
        a ``recovery`` that is neither ``"invisible"`` nor
        ``"in_cells"`` — before ctypes could truncate. Inherited from the Zig surface: the index read hands
        the model name back raw, so one carrying ``&``, ``<`` or ``"``
        reads back entity-escaped, and a tab, LF or CR in it reads back
        as written here while a conforming XML parser normalizes them
        to spaces (attribute values) — use plain spaces.

        Requires libzlsx 0.9.0+ (``zlsx_editor_set_embeddings``).
        """
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EMBEDDING_WRITE:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_set_embeddings "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        if not isinstance(model, str):
            raise TypeError(f"model must be a str, not {type(model).__name__}")
        if not isinstance(dtype, str):
            raise TypeError(f"dtype must be a str, not {type(dtype).__name__}")
        if not isinstance(recovery, str):
            raise TypeError(f"recovery must be a str, not {type(recovery).__name__}")
        flags = self._EMB_RECOVERY_MODES.get(recovery)
        if flags is None:
            raise ValueError(
                f"recovery must be one of {sorted(self._EMB_RECOVERY_MODES)}, not {recovery!r}"
            )
        dim_v = self._u32("dim", dim)
        if isinstance(coverages, (str, bytes, dict)):
            raise TypeError("coverages must be a sequence of coverage dicts")
        covs = list(coverages)
        tomb = int(_ffi.lib.zlsx_emb_tombstone())
        # Every buffer the descriptors point into lives in `keep` until
        # the call returns; ctypes does not own what it points at.
        keep: list = []
        arr = (_ffi.EmbCoverageV1 * max(len(covs), 1))()
        for i, c in enumerate(covs):
            if not isinstance(c, dict):
                raise TypeError(f"coverage {i} must be a dict, not {type(c).__name__}")
            unknown = set(c) - self._EMB_COVERAGE_KEYS
            if unknown:
                raise ValueError(f"coverage {i}: unknown key(s) {sorted(unknown)}")
            missing = (self._EMB_COVERAGE_KEYS - {"include_formulas"}) - set(c)
            if missing:
                raise ValueError(f"coverage {i}: missing key(s) {sorted(missing)}")
            e = arr[i]
            for key in ("id", "range", "column"):
                val = c[key]
                if not isinstance(val, str):
                    raise TypeError(f"coverage {i}: {key} must be a str, not {type(val).__name__}")
                raw = val.encode("utf-8")
                buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\0")
                keep.append(buf)
                setattr(e, key, ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)))
                setattr(e, f"{key}_len", len(raw))
            e.sheet_idx = self._u32(f"coverage {i}: sheet", c["sheet"])
            inc = c.get("include_formulas", False)
            if not isinstance(inc, bool):
                raise TypeError(f"coverage {i}: include_formulas must be a bool")
            e.include_formulas = 1 if inc else 0
            e.vectors, e.vectors_len = _vector_buffer(f"coverage {i}: vectors", c["vectors"], dim_v, keep)
            e.hashes, e.hashes_len = _hash_buffer(f"coverage {i}: hashes", c["hashes"], tomb, keep)
        model_raw = model.encode("utf-8")
        model_buf = (ctypes.c_ubyte * max(len(model_raw), 1)).from_buffer_copy(model_raw or b"\0")
        dtype_raw = dtype.encode("utf-8")
        dtype_buf = (ctypes.c_ubyte * max(len(dtype_raw), 1)).from_buffer_copy(dtype_raw or b"\0")
        self._structural_call(
            "zlsx_editor_set_embeddings", _ffi.lib.zlsx_editor_set_embeddings,
            self._handle, model_buf, len(model_raw), dim_v,
            dtype_buf, len(dtype_raw), arr, len(covs), flags,
        )
        del keep

    def embeddable_rows(
        self,
        sheet: int,
        range: str,
        column: str,
        *,
        include_formulas: bool = False,
    ) -> list[dict]:
        """The rows of ``column`` over ``range`` on sheet ``sheet`` that
        carry embeddable content — ``Workbook.embeddableRows`` on the
        editor handle, as ``zlsx embed --extract`` reports them: one
        ``{"kind": "embed_row", "row": N, "text": "…", "hash": H}``
        record per row in range order, parsed from the same NDJSON
        bytes the CLI prints (docs/cli.md, "embed --extract").
        ``row`` is the 1-based sheet row; ``text`` is the cell as a
        reader sees it (a shared or inline string's runs joined,
        entities resolved; a number's ``<v>`` as written; an error's
        literal, ``#N/A``; a boolean as ``"1"`` / ``"0"``); ``hash`` is
        the canonical xxh3-64 content
        hash :meth:`set_embeddings` stores beside the vector — an
        ``int`` in ``[0, 2**64)``, the value :meth:`Embeddings.hashes`
        reads back — so read → embed → write is one shape::

            rows = ed.embeddable_rows(0, "A2:A100", "A")
            vectors = embed([r["text"] for r in rows])       # (len(rows), dim)
            by_row = {r["row"]: (v, r["hash"]) for r, v in zip(rows, vectors)}
            first, last = 2, 100
            ed.set_embeddings(model, dim, [{
                "id": "body", "sheet": 0, "range": "A2:A100", "column": "A",
                "vectors": [by_row[r][0] if r in by_row else [0.0] * dim
                            for r in range(first, last + 1)],
                "hashes": [by_row[r][1] if r in by_row else None      # None = tombstone
                           for r in range(first, last + 1)],
            }])

        Rows with nothing embeddable are omitted, not returned empty
        — a covered row missing here is a tombstone (``None``) on the
        write, the state ``--prune`` would leave it in. ``[]`` for a
        range with none. ``include_formulas`` admits formula cells with
        a cached value — the coverage flag's reading, so the read
        matches the coverage it feeds.

        Read over the editor's current parts. A sheet this editor
        holds staged cell writes (:meth:`set_cell`, or the header cell
        :meth:`rename_table_column` stages on the host sheet), cell
        styles (:meth:`set_cell_style`) or appended rows
        (:meth:`append_rows`) for refuses with a
        :class:`ZlsxError`
        named ``SheetHasUnsavedMutations`` / ``SheetHasUnsavedAppends``
        — the parsed view the read walks does not carry them, so a row
        would answer with its saved content and a hash the staged value
        turns stale the moment it lands; save and re-open, or read
        before the writes. Statements about the call raise a plain
        :class:`ZlsxError` named after the cause: ``InvalidRange`` (the
        range, or a column outside it), ``SheetIndexOutOfRange``. A
        workbook the read cannot serve faithfully refuses with a
        :class:`ZlsxRefusal` (``error_name``) rather than return a
        record that lies: ``MissingRelationship`` / ``MissingSheetPart``
        (the sheet's part is unreachable), ``MalformedSheetXml`` (a
        sheet part the view cannot parse, or a row or cell it cannot
        place — no ``r``, or one it cannot read: 0, non-numeric, past
        the limit — or a ref under another row),
        ``MalformedSharedStringsXml`` (a table it cannot parse), and
        a cell value the read cannot carry — ``UnsupportedCellValue`` (a
        boolean ``<v>`` that is not 0 / 1, a ``<v>`` the number
        canonicalizer cannot read — a comma decimal, ``NaN`` — a
        ``t="d"`` ISO-8601 date, a ``t`` this reader does not know, a
        shared-string index that is not a number, an entity the decoder
        does not know), ``SstIndexOutOfRange``, ``InvalidUtf8``,
        ``UnicodeNormalizationFailed``. Shapes are checked here first: a
        ``TypeError`` for a non-string range or column, a non-bool
        ``include_formulas``, a bool where the sheet index belongs.

        Requires libzlsx 0.9.0+ (``zlsx_editor_embeddable_rows_ndjson``).
        """
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EMBEDDABLE_ROWS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_embeddable_rows_ndjson "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        sheet_v = self._u32("sheet", sheet)
        if not isinstance(range, str):
            raise TypeError(f"range must be a str, not {type(range).__name__}")
        if not isinstance(column, str):
            raise TypeError(f"column must be a str, not {type(column).__name__}")
        if not isinstance(include_formulas, bool):
            raise TypeError("include_formulas must be a bool")
        import json

        range_raw = range.encode("utf-8")
        range_buf = (ctypes.c_ubyte * max(len(range_raw), 1)).from_buffer_copy(range_raw or b"\0")
        column_raw = column.encode("utf-8")
        column_buf = (ctypes.c_ubyte * max(len(column_raw), 1)).from_buffer_copy(column_raw or b"\0")
        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        diag = _ffi.DiagV1()
        diag.struct_size = ctypes.sizeof(_ffi.DiagV1)
        rc = _ffi.lib.zlsx_editor_embeddable_rows_ndjson(
            self._handle, sheet_v,
            range_buf, len(range_raw), column_buf, len(column_raw),
            1 if include_formulas else 0,
            ctypes.byref(out_ptr), ctypes.byref(out_len),
            ctypes.byref(diag), self._err, _ERR_BUF_LEN,
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(f"zlsx_editor_embeddable_rows_ndjson: {_decode_err(self._err)}")
            if not out_len.value:
                return []
            text = ctypes.string_at(out_ptr, out_len.value).decode("utf-8")
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)
        return [json.loads(line) for line in text.split("\n") if line]

    def prune_embeddings(self) -> dict:
        """The redaction sweep — ``Workbook.pruneEmbeddings`` on the
        editor handle, what ``zlsx embed --prune`` runs: every slot
        whose row is no longer embeddable becomes a tombstone
        (:meth:`Embeddings.valid_mask` false, ``hashes`` the tombstone)
        and its vector is zeroed; the coverage's count and range never
        change. Content that drifted but is still embeddable is
        counted ``stale`` and never redacted — deleting a vector because
        its text was *edited* would lose data you never asked to lose;
        re-embed those rows. Staged in memory, committed by
        :meth:`save`; a set with nothing to redact rewrites nothing.

        Returns the counts as a dict — the fields of the
        ``{"kind": "prune", ...}`` record the CLI prints::

            {"redacted": 1,      # slots turned into tombstones this call
             "stale": 0,         # content drifted, still embeddable — left as-is
             "fresh": 2,         # hash matches the row's content
             "valid_empty": 0}   # a tombstone whose row is still empty

        A workbook with no embedding set, or a stripped one (the
        recovery record alone), returns every count 0. Each row is
        judged through :meth:`embeddable_rows`' reading, so a row that
        read fresh there reads fresh here: the hashes that read hands
        over, written by :meth:`set_embeddings`, prune as all
        ``fresh``.

        A staged :meth:`set_cell` on a covered row is judged as staged,
        never fresh: a blank (``None``) cell redacts its slot, any
        other value counts ``stale``. A covered sheet with staged
        :meth:`append_rows` raises :class:`ZlsxError`
        (``SheetHasUnsavedAppends``, the read's rule) — save first.
        Refusals (:class:`ZlsxRefusal`, ``error_name``), each before
        the first part write: ``MalformedEmbeddingSet`` (a set the
        index read refuses — a coverage range it cannot parse, a binary
        part with the wrong magic, a count that disagrees with its
        header), ``MissingEmbeddingPart`` (the index's rels, or a vec /
        hash part it names, gone from the archive), and the read's own
        verdicts on a covered cell — ``MissingRelationship`` /
        ``MissingSheetPart``, ``MalformedSheetXml``,
        ``MalformedSharedStringsXml``, ``UnsupportedCellValue``,
        ``SstIndexOutOfRange``, ``InvalidUtf8``,
        ``UnicodeNormalizationFailed`` — a cell the read cannot carry
        stops the sweep whole rather than redact a row that has text.
        The recalc transactions (:meth:`mark_recalc_on_load` + save,
        :meth:`save_with_recalc`, :meth:`recalculate`) rebuild their
        candidate from the archive as opened and cannot carry this
        sweep: after a prune that removed or replaced a part they raise
        ``RecalcRequiresReopen`` (the rule :meth:`set_embeddings`
        documents) — call them before it, or save and re-open.

        Requires libzlsx 0.9.0+ (``zlsx_editor_prune_embeddings``).
        """
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EMBEDDING_SWEEPS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_prune_embeddings "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        report = _ffi.PruneReportV1()
        report.struct_size = ctypes.sizeof(_ffi.PruneReportV1)
        self._structural_call(
            "zlsx_editor_prune_embeddings", _ffi.lib.zlsx_editor_prune_embeddings,
            self._handle, ctypes.byref(report),
        )
        return {
            "redacted": int(report.redacted),
            "stale": int(report.stale),
            "fresh": int(report.fresh),
            "valid_empty": int(report.valid_empty),
        }

    def strip_embeddings(self) -> None:
        """Remove every embedding artefact — ``Workbook.stripEmbeddings``
        on the editor handle, what ``zlsx embed --strip`` runs: the
        ``xl/zlsxEmbeddings/`` directory whole (whatever the archive
        holds there, not only what the index names), the workbook→index
        relationship, and the recovery record from all three carriers
        (the hidden ``_zlsxRecovery`` defined names, the
        ``docProps/custom.xml`` property — the part itself only when
        nothing else is left in it — and the ``recovery_in_cells``
        sheet). The pre-share operation: a later :func:`embeddings`
        reports ``absent``, not ``stripped`` — you asked for the
        nothing. Idempotent; a no-op on a workbook that never had
        embeddings, and on a partially stripped one. Staged in memory,
        committed by :meth:`save`.

        The ``recovery_in_cells`` sheet — found by its reserved name
        ``zlsxRecovery``, however cased (the write's rule) — when present,
        goes through the
        editor's own :meth:`delete_sheet` path so sheet indices stay
        honest, and only then do its rules apply — judged before the
        first part is removed: :class:`ZlsxError`
        ``SheetDeleteRequiresCleanState`` (staged cell writes, cell
        styles or appended rows on any sheet — save first), :class:`ZlsxRefusal`
        ``CannotDeleteLastSheet``, and every index above the deleted
        sheet's shifts down by one; :class:`ZlsxError`
        ``StructuralEditIncomplete`` is an editor holding a torn
        structural edit (this strip's own delete, or an earlier one —
        discard it). Refusals otherwise:
        ``MalformedWorkbookXml`` (an ``xl/workbook.xml`` the strip of
        the record's chunk names cannot walk — judged before the first
        removal) and the delete's verdicts should the cells sheet be
        present (``MissingRelationship``, a carrier the cross-sheet
        sweeps cannot read —
        ``MalformedChartXml``, ``MalformedExtensionXml``, …). A failure
        after the first removal leaves the staged set partially
        stripped: discard the editor without saving, or call again —
        the strip is re-runnable, unless the cells-sheet delete itself
        tore past its pre-flights (then the next call and the save
        raise ``StructuralEditIncomplete`` — discard the editor). A
        cell that merely spells the record's magic is user text and
        stays. The recalc transactions rebuild their candidate from the
        archive as opened and cannot carry this strip: after it they
        raise ``RecalcRequiresReopen`` (the rule :meth:`set_embeddings`
        documents) — call them before it, or save and re-open.

        Requires libzlsx 0.9.0+ (``zlsx_editor_strip_embeddings``).
        """
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EMBEDDING_SWEEPS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_strip_embeddings "
                "(requires 0.9.0+); upgrade libzlsx"
            )
        self._structural_call(
            "zlsx_editor_strip_embeddings", _ffi.lib.zlsx_editor_strip_embeddings,
            self._handle,
        )

    def doc_props(self) -> dict:
        """Read the workbook's ``docProps`` metadata.

        Returns a dict with one key per field (``creator``,
        ``last_modified_by``, ``company``, …) plus
        ``has_custom_properties``. Absent fields are ``None``.

        These parts round-trip untouched through every edit, so a
        pipeline that masks cell values still ships the original
        author's name unless it scrubs them — see
        :meth:`strip_doc_props`.

        Requires libzlsx 0.5.0+.
        """
        if not _ffi._HAS_DOCPROPS:
            raise ZlsxError("libzlsx too old: zlsx_editor_docprop_at unavailable")

        out: dict = {}
        ptr = ctypes.POINTER(ctypes.c_ubyte)()
        length = ctypes.c_size_t(0)
        for name, field_id in _ffi.DOCPROP_FIELDS.items():
            rc = _ffi.lib.zlsx_editor_docprop_at(
                self._handle,
                ctypes.c_uint32(field_id),
                ctypes.byref(ptr),
                ctypes.byref(length),
            )
            if rc == -2:
                raise ZlsxError("zlsx_editor_docprop_at: could not read docProps")
            if rc != 0:
                raise ZlsxError(f"zlsx_editor_docprop_at({name}): rc={rc}")
            if length.value == 0:
                out[name] = None
            else:
                out[name] = bytes(
                    ctypes.cast(
                        ptr, ctypes.POINTER(ctypes.c_ubyte * length.value)
                    ).contents
                ).decode("utf-8", "replace")

        has_custom = _ffi.lib.zlsx_editor_has_custom_properties(self._handle)
        if has_custom < 0:
            raise ZlsxError("zlsx_editor_has_custom_properties failed")
        out["has_custom_properties"] = bool(has_custom)
        return out

    def strip_doc_props(self, strip_timestamps: bool = False) -> None:
        """Remove identifying document metadata, staged for the next
        :meth:`save`.

        Drops ``dc:creator``, ``cp:lastModifiedBy``, title/subject/
        description/keywords/category, ``Company``, ``Manager``,
        ``HyperlinkBase`` and the whole ``docProps/custom.xml`` part.
        Cell data is untouched.

        ``strip_timestamps`` additionally removes created/modified/
        revision. Those are kept by default: rarely identifying on
        their own, and removing them visibly empties Excel's
        document-info pane.

        A part this rewrites or drops is an install: a recalc transaction
        afterwards (:meth:`mark_recalc_on_load`, :meth:`recalculate`,
        :meth:`save_with_recalc`) raises ``RecalcRequiresReopen`` — run
        it first, or save and re-open; a strip that changes nothing
        installs nothing.

        Requires libzlsx 0.5.0+.
        """
        if not _ffi._HAS_DOCPROPS:
            raise ZlsxError("libzlsx too old: zlsx_editor_strip_doc_props unavailable")
        rc = _ffi.lib.zlsx_editor_strip_doc_props(
            self._handle,
            ctypes.c_int32(1 if strip_timestamps else 0),
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_editor_strip_doc_props: {_decode_err(self._err)}")

    def save(self, out_path: Union[str, Path]) -> None:
        """Write the (mutated) workbook atomically to ``out_path``.
        Pass the same path as the source to overwrite in place.

        Raises :class:`ZlsxError` on failure — among its names
        ``StylesPartChanged``: a style registered here (:meth:`add_style`
        / :meth:`add_dxf` / :meth:`intern_num_fmt` / :meth:`set_cell_style`)
        mapped against a styles part the package no longer resolves to,
        or one the extension can no longer read, at the save — a
        structural edit created the part the workbook's styles
        relationship names (:meth:`add_sheet` on a package whose
        relationship targets a missing worksheet name). Re-open and
        register again."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        encoded = str(out_path).encode("utf-8")
        rc = _ffi.lib.zlsx_editor_save(
            self._handle,
            encoded,
            len(encoded),
            self._err,
            _ERR_BUF_LEN,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_editor_save: {_decode_err(self._err)}")

    # ── Formula engine (M9a2) ──────────────────────────────────────

    @classmethod
    def from_bytes(cls, data: bytes) -> "Editor":
        """Open an editor over a workbook already in memory. ``data``
        is copied — the borrow ends when this returns."""
        if not _ffi._HAS_SAVE_BUFFER:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_open_buffer "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        obj = cls.__new__(cls)
        obj._err = ctypes.create_string_buffer(_ERR_BUF_LEN)
        buf = (ctypes.c_ubyte * len(data)).from_buffer_copy(data)
        handle = _ffi.editor_handle()
        rc = _ffi.lib.zlsx_open_buffer(
            buf, len(data), ctypes.byref(handle), obj._err, _ERR_BUF_LEN
        )
        if rc != _ffi.ZLSX_OK:
            raise ZlsxError(f"zlsx_open_buffer: {_decode_err(obj._err)}")
        obj._handle = handle.value
        return obj

    def save_to_buffer(self) -> bytes:
        """Serialize the editor's current state — staged mutations
        included — to memory. An untouched editor returns the source
        bytes verbatim. Raises :class:`ZlsxError` as :meth:`save` does
        (``StylesPartChanged`` among the names)."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_SAVE_BUFFER:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_save_to_buffer "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        out_ptr = ctypes.POINTER(ctypes.c_ubyte)()
        out_len = ctypes.c_size_t(0)
        rc = _ffi.lib.zlsx_editor_save_to_buffer(
            self._handle, ctypes.byref(out_ptr), ctypes.byref(out_len),
            self._err, _ERR_BUF_LEN,
        )
        if rc != _ffi.ZLSX_OK:
            raise ZlsxError(f"zlsx_editor_save_to_buffer: {_decode_err(self._err)}")
        try:
            # One copy at the reported length; string_at is
            # length-delimited so deflate's embedded NULs survive.
            return ctypes.string_at(out_ptr, out_len.value)
        finally:
            _ffi.lib.zlsx_buffer_release(out_ptr, out_len)

    # ── S3d slice 1: styles on an opened workbook ─────────────────────

    def _styles_available(self) -> None:
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EDITOR_STYLES:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_add_style / "
                "add_dxf / intern_num_fmt / set_cell_style (requires 0.9.0+); "
                "upgrade libzlsx"
            )

    def add_style(self, style: "Style") -> int:
        """Register a cell style on this workbook and return the
        ``s="…"`` index its record takes in the saved ``xl/styles.xml``
        — the slot after the records the part already holds (the part is
        extended at :meth:`save` / :meth:`save_to_buffer` /
        :meth:`save_with_recalc`, every other byte preserved; a
        workbook without the part gets it whole, with its relationship
        and content type — an ``<Override>`` the package already holds
        for the name is re-typed, unless it is a case-variant twin's,
        which stays, typing the twin — the created part then takes the
        manifest's ``Default`` for its extension; a part held without
        either, or with a declaration lacking its ``ContentType``, gains
        it (unless a ``Default`` already types it as the stylesheet) —
        one the package declares under another type keeps that
        declaration).
        Feed the index to
        :meth:`set_cell_style`. The reader (:class:`Book`, ``zlsx
        styles``) still addresses ``xl/styles.xml`` literally: an index
        registered against a part under another name resolves to none
        there (pre-existing). The fresh writer's :class:`Style`, the
        same fields and the same bytes in the file.

        Dedup is within one save, against this editor's registrations —
        never against the part's own records: registering a style the
        workbook already spells appends a second record. A save drains
        the registrations; the next one reads the extended part afresh,
        so indices keep counting up across saves in one editor.
        :meth:`save_to_buffer` and :meth:`save_with_recalc` carry the
        registrations as :meth:`save` does; :meth:`recalculate` and
        :meth:`mark_recalc_on_load` leave them staged for the save
        after them.

        The save itself may raise :class:`ZlsxError` ``StylesPartChanged``
        when the part this registration mapped against moved underneath
        it (see :meth:`save`).

        Raises :class:`ZlsxRefusal` ``MalformedStylesXml`` — nothing
        staged, the editor still saves the passthrough — when the
        workbook's styles part cannot take an extension (no
        ``<styleSheet>`` root, a self-closed one or one whose default
        namespace is not the main spreadsheetml one (Transitional or
        ISO-Strict), an element that never closes, a stray
        closing tag between tables or records, a table out of the
        schema's order, a table or a record under a prefix, inside a
        markup-compatibility element (``AlternateContent`` / ``Choice``
        / ``Fallback``) or redeclaring its default namespace to a URI
        other than the root's, numFmt ids leaving no room for the
        format (the next id past 4294967295) —
        or the relationship's target is a part the package holds that
        is no stylesheet — or, the part absent, an entry under
        ``xl/styles.xml/`` so no part may be created at the
        conventional name);
        :class:`ZlsxError` ``InvalidFontName`` / ``InvalidNumberFormat``
        for an empty font name or format string (judged here, as
        :meth:`Writer.add_style` judges them — before the part);
        ``InvalidStyle`` for one that is not XML text throughout (a C0
        control other than tab, LF or CR, U+FFFE / U+FFFF; a ``str`` is
        valid UTF-8 already) and
        ``InvalidStyle`` for a
        non-finite or non-positive font size — where :meth:`Writer.add_style` names
        the writer's ``InvalidFontSize``: the editor folds the plan's
        verdicts as ``Workbook.addStyle`` does."""
        self._styles_available()
        spec, keepalive = _style_spec(style)
        out = ctypes.c_uint32(0)
        try:
            self._structural_call(
                "zlsx_editor_add_style", _ffi.lib.zlsx_editor_add_style, self._handle, ctypes.byref(spec), ctypes.byref(out)
            )
        finally:
            del keepalive
        return int(out.value)

    def add_dxf(self, dxf: "Dxf") -> int:
        """Register a differential format on this workbook and return
        the ``dxfId`` its record takes in the saved part — after the
        ``<dxf>`` records it already holds. :meth:`add_style`'s rules
        (dedup within the save, the refusal, the drain at save) and its
        font-size verdict: a non-finite or non-positive size is
        :class:`ZlsxError` ``InvalidStyle``, judged after the part."""
        self._styles_available()
        c = _dxf_spec(dxf)
        out = ctypes.c_uint32(0)
        self._structural_call("zlsx_editor_add_dxf", _ffi.lib.zlsx_editor_add_dxf, self._handle, ctypes.byref(c), ctypes.byref(out))
        return int(out.value)

    def intern_num_fmt(self, format_code: str) -> int:
        """Intern an OOXML number format (``"0.00"``, ``"m/d/yyyy"``) on
        this workbook and return the ``numFmtId`` it takes in the saved
        part: the first free id above every ``<numFmt>`` of the part's
        ``<numFmts>`` table and every custom id an ``<xf>`` names (a
        dxf's inline format is not counted), 164
        at least; the same id for the same string within one save.
        A :class:`Style` with ``number_format`` set interns its format
        by itself — this is for a caller writing ``numFmtId`` elsewhere.
        :meth:`add_style`'s refusal — the part first: a part the
        extension cannot read, or one whose numFmt ids leave no room,
        is the :class:`ZlsxRefusal` whatever the format; then
        :class:`ZlsxError` ``InvalidStyle`` for an empty string, or one
        that is not XML text throughout (a C0 control other than tab,
        LF or CR, U+FFFE / U+FFFF; a ``str`` is valid UTF-8 already) —
        tab, LF and CR are carried as character references."""
        self._styles_available()
        code = format_code.encode("utf-8")
        buf = (ctypes.c_ubyte * max(len(code), 1)).from_buffer_copy(code or b"\x00")
        out = ctypes.c_uint32(0)
        try:
            self._structural_call(
                "zlsx_editor_intern_num_fmt",
                _ffi.lib.zlsx_editor_intern_num_fmt,
                self._handle,
                ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)),
                len(code),
                ctypes.byref(out),
            )
        finally:
            del buf
        return int(out.value)

    def set_cell_style(self, sheet_idx: int, row: int, col: int, style_idx: int) -> None:
        """Stage a style on the cell at (``row``, ``col``) of
        ``sheet_idx`` — :meth:`set_cell`'s spelling: ``row`` 1-based,
        ``col`` 0-based. After the save the cell's ``s="…"`` is
        ``style_idx``: a slot the workbook's ``<cellXfs>`` already
        holds, or one :meth:`add_style` returned for this save. A cell
        the sheet lacks is created empty with the style (the formatted
        blank Excel writes); a cell with a value, staged or not, keeps
        it; the last call for a cell wins, and a delete of the cell wins
        over its style. A staged style is a staged cell write to the
        structural edits (``RowEditRequiresCleanSheet`` /
        ``ColEditRequiresCleanSheet``, as for a staged value),
        :meth:`append_rows` and :meth:`embeddable_rows`
        (``SheetHasUnsavedMutations``); on a sheet with appended rows it
        refuses ``SheetHasUnsavedAppends``. The sheet is re-emitted at
        save as a sheet with a :meth:`set_cell` is — its ``<sheetData>``
        regenerated from the typed view, row attributes (heights, hidden,
        spans), shared- and array-formula group attributes and a cell's
        metadata attributes not carried, a rich
        inline string keeping its first run's text only, ``<dimension>``
        not widened, a cell without an ``r`` attribute or a row holding
        no cell dropped (:meth:`set_cell`'s rule, pre-existing) — so a
        style alone costs what a value write costs.

        Raises :class:`ZlsxError` ``UnknownStyleIndex`` past both ranges
        (judged before anything is staged), ``SheetIndexOutOfRange``,
        ``RowIndexOutOfRange``, ``ColumnIndexOutOfRange``; the
        :class:`ZlsxRefusal` of :meth:`add_style`. In order: the sheet
        index, the appends guard, the row, the column; then the part;
        then the style index. The four indices are
        bounded before ``ctypes`` narrows them (``2**32`` is
        ``ValueError``, ``1.9`` ``TypeError`` — :meth:`insert_row`'s
        rule), never wrapped to another sheet, row or style. The save
        itself may raise ``StylesPartChanged`` (see :meth:`save`).

        A style that sets no fill or border names the part's records 0
        (``fillId="0"``, ``borderId="0"``, and ``xfId="0"``) — the none
        fill, the empty border and the Normal cell style every known
        producer writes there, the OOXML convention Excel relies on; a
        part whose record 0 is something else would give such a style
        that record."""
        self._styles_available()
        self._structural_call(
            "zlsx_editor_set_cell_style",
            _ffi.lib.zlsx_editor_set_cell_style,
            self._handle,
            self._u32("sheet_idx", sheet_idx),
            self._u32("row", row),
            self._u32("col", col),
            self._u32("style_idx", style_idx),
        )

    # ── S3d slice 2: the per-sheet registrations on an opened sheet ──

    def _sheet_attachments_available(self) -> None:
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EDITOR_SHEET_ATTACHMENTS:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_set_column_width / "
                "add_merged_cell / add_comment / … (requires 0.9.0+); "
                "upgrade libzlsx"
            )

    @staticmethod
    def _text_arg(name: str, value: str):
        """A ``str`` as the boundary takes it: a ``(pointer, length)``
        pair over its UTF-8 bytes and the buffer keeping them alive."""
        if not isinstance(value, str):
            raise TypeError(f"{name} must be a str, not {type(value).__name__}")
        raw = value.encode("utf-8")
        buf = (ctypes.c_ubyte * max(len(raw), 1)).from_buffer_copy(raw or b"\x00")
        return ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)), len(raw), buf

    def set_column_width(self, sheet_idx: int, col_idx: int, width: float) -> None:
        """Set the width of column ``col_idx`` (0-based) on
        ``sheet_idx``, in Excel's character units. At save a ``<col>``
        record the sheet holds over the column is split around it, its
        other attributes (``style``, ``hidden``, …) kept; a column no
        record covers is written as the writer writes it. Raises
        :class:`ZlsxError` ``InvalidColumnWidth`` (not finite and
        positive), ``ColumnOutOfRange``, ``SheetIndexOutOfRange``; the
        :class:`ZlsxRefusal` ``MalformedSheetXml`` at the sheet's first
        registration (see :meth:`add_merged_cell`)."""
        self._sheet_attachments_available()
        self._structural_call(
            "zlsx_editor_set_column_width",
            _ffi.lib.zlsx_editor_set_column_width,
            self._handle,
            self._u32("sheet_idx", sheet_idx),
            self._u32("col_idx", col_idx),
            ctypes.c_float(float(width)),
        )

    def set_row_height(self, sheet_idx: int, row_idx: int, height: float) -> None:
        """Set the height of row ``row_idx`` (0-based) on ``sheet_idx``,
        in points (at most 409.5). At save the ``<row>`` the sheet holds
        gains ``ht`` + ``customHeight`` on its open tag; one it lacks is
        created empty in row order (a ``<row>`` without a readable ``r``
        is neither matched nor an anchor). Raises :class:`ZlsxError`
        ``InvalidRowHeight``, ``RowOutOfRange``."""
        self._sheet_attachments_available()
        self._structural_call(
            "zlsx_editor_set_row_height",
            _ffi.lib.zlsx_editor_set_row_height,
            self._handle,
            self._u32("sheet_idx", sheet_idx),
            self._u32("row_idx", row_idx),
            ctypes.c_float(float(height)),
        )

    def freeze_panes(self, sheet_idx: int, rows: int = 0, cols: int = 0) -> None:
        """Freeze the top ``rows`` rows and the left ``cols`` columns
        of ``sheet_idx``. At save the ``<pane>`` of the sheet's first
        ``<sheetView>`` is replaced (a ``<selection>`` naming a pane the
        new split lacks is left), or created — the view and the views
        with it. Both 0 registers nothing (and clears a freeze staged
        earlier). The checked form: ``rows``
        past 1048575 / ``cols`` past 16383 raise :class:`ZlsxError`
        ``RowOutOfRange`` / ``ColumnOutOfRange``, never clamped."""
        self._sheet_attachments_available()
        self._structural_call(
            "zlsx_editor_freeze_panes",
            _ffi.lib.zlsx_editor_freeze_panes,
            self._handle,
            self._u32("sheet_idx", sheet_idx),
            self._u32("rows", rows),
            self._u32("cols", cols),
        )

    def set_auto_filter(self, sheet_idx: int, range_str: str) -> None:
        """Set the auto-filter range (``"A1:D1"``) of ``sheet_idx``. At
        save the sheet's ``<autoFilter>`` is replaced whole — its filter
        columns and sort state with it — or created; a
        ``_xlnm._FilterDatabase`` defined name naming the old range is
        left as the producer wrote it. Raises :class:`ZlsxError`
        ``InvalidAutoFilterRange``."""
        self._sheet_attachments_available()
        p, n, keep = self._text_arg("range_str", range_str)
        try:
            self._structural_call(
                "zlsx_editor_set_auto_filter",
                _ffi.lib.zlsx_editor_set_auto_filter,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                p,
                n,
            )
        finally:
            del keep

    def add_merged_cell(self, sheet_idx: int, range_str: str) -> None:
        """Merge ``range_str`` (``"A1:B2"``, at least two cells) on
        ``sheet_idx``. At save the sheet's ``<mergeCells>`` is extended
        after the records it holds (its ``count`` rewritten where it
        spells one), or created at its schema slot. Raises
        :class:`ZlsxError` ``InvalidMergeRange``, ``MergeRangeOverlaps``
        (a cell the sheet's merges or this editor's staged merges already
        cover — Excel repairs overlapping merges by dropping them; judged
        before anything is staged).

        The first registration on a sheet reads its part: a part the
        splice cannot extend in place raises :class:`ZlsxRefusal`
        ``MalformedSheetXml`` (no ``<worksheet>`` root, a self-closed one,
        an element that never closes, one of the elements the splice
        writes under a prefix or inside an ``mc:AlternateContent`` block,
        a ``<col>`` record without a readable ``min`` / ``max``, a rule
        priority leaving no room for the staged rules), nothing staged,
        so a refused editor still saves the passthrough.
        Every other byte of the part is preserved. A staged registration
        is a staged cell write to the structural edits
        (``RowEditRequiresCleanSheet`` / ``ColEditRequiresCleanSheet``),
        :meth:`delete_sheet` (``SheetDeleteRequiresCleanState``) and the
        embedding sweeps — its refs are pre-shift; it rides beside
        :meth:`append_rows`; :meth:`save`, :meth:`save_to_buffer` and
        :meth:`save_with_recalc` carry it, and drain it. A C0 control
        byte (other than tab, LF, CR) in any registered text is
        ``ZlsxError`` ``InvalidXmlByte`` at the registration, nothing
        staged. A staged ``location`` or formula naming *another* sheet
        is neither rewritten nor refused by a later :meth:`rename_sheet`,
        :meth:`delete_sheet` or row / column edit on that sheet — save
        first."""
        self._sheet_attachments_available()
        p, n, keep = self._text_arg("range_str", range_str)
        try:
            self._structural_call(
                "zlsx_editor_add_merged_cell",
                _ffi.lib.zlsx_editor_add_merged_cell,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                p,
                n,
            )
        finally:
            del keep

    def add_hyperlink(self, sheet_idx: int, range_str: str, url: str) -> None:
        """Attach an external hyperlink to ``range_str`` on
        ``sheet_idx``: a ``<hyperlink r:id>`` in the sheet's
        ``<hyperlinks>`` (extended or created) and a
        ``TargetMode="External"`` relationship in the sheet's rels
        (extended or created, the id past the highest it spells). A
        hyperlink over a cell one already covers is not judged (the
        writer's rule). Raises :class:`ZlsxError`
        ``InvalidHyperlinkRange``, ``InvalidHyperlinkUrl`` (empty)."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        up, un, uk = self._text_arg("url", url)
        try:
            self._structural_call(
                "zlsx_editor_add_hyperlink",
                _ffi.lib.zlsx_editor_add_hyperlink,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                up,
                un,
            )
        finally:
            del rk, uk

    def add_internal_hyperlink(self, sheet_idx: int, range_str: str, location: str) -> None:
        """Attach a workbook-internal hyperlink (``location`` such as
        ``"Sheet2!A1"``) to ``range_str`` on ``sheet_idx`` — a
        ``<hyperlink location>``, no relationship. Raises
        :class:`ZlsxError` ``InvalidHyperlinkRange``,
        ``InvalidHyperlinkLocation`` (empty)."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        lp, ln, lk = self._text_arg("location", location)
        try:
            self._structural_call(
                "zlsx_editor_add_internal_hyperlink",
                _ffi.lib.zlsx_editor_add_internal_hyperlink,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                lp,
                ln,
            )
        finally:
            del rk, lk

    def add_comment(self, sheet_idx: int, ref: str, author: str, text: str) -> None:
        """Attach a plain-text note to the single cell ``ref`` on
        ``sheet_idx``. At save the comments part the sheet's
        relationships name is extended (a known author keeps its id),
        else ``xl/comments{N}.xml`` is created with its relationship and
        content type; the VML drawing the sheet's ``<legacyDrawing>``
        names is extended with a note shape (ids past the highest it
        spells), else ``xl/drawings/vmlDrawing{N}.vml`` is created with
        the element. Raises :class:`ZlsxError` ``InvalidCommentRef``
        (empty, or a range), ``InvalidHyperlinkRange`` (not a cell),
        ``CommentRefTaken`` (a cell the part or a staged comment already
        annotates — one note per cell; judged before anything is
        staged); the :class:`ZlsxRefusal` ``MalformedCommentsXml`` /
        ``MalformedVmlDrawing`` / ``MalformedSheetRels`` for a part or a
        relationship the sheet's first comment cannot follow."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("ref", ref)
        ap, an, ak = self._text_arg("author", author)
        tp, tn, tk = self._text_arg("text", text)
        try:
            self._structural_call(
                "zlsx_editor_add_comment",
                _ffi.lib.zlsx_editor_add_comment,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                ap,
                an,
                tp,
                tn,
            )
        finally:
            del rk, ak, tk

    def add_data_validation_list(self, sheet_idx: int, range_str: str, values) -> None:
        """Attach a list (dropdown) validation to ``range_str`` on
        ``sheet_idx``: ``values`` a non-empty iterable of at most 256
        strings, none empty, none holding a comma or a double quote
        (:class:`ZlsxError` ``InvalidDataValidation``). At save the
        sheet's ``<dataValidations>`` is extended (its ``count``
        rewritten), or created; a validation over a cell one already
        covers is not judged (the writer's rule)."""
        self._sheet_attachments_available()
        items = [v if isinstance(v, str) else str(v) for v in values]
        rp, rn, rk = self._text_arg("range_str", range_str)
        raws = [v.encode("utf-8") for v in items]
        bufs = [
            (ctypes.c_ubyte * max(len(r), 1)).from_buffer_copy(r or b"\x00") for r in raws
        ]
        u8p = ctypes.POINTER(ctypes.c_ubyte)
        ptrs = (u8p * max(len(bufs), 1))(*[ctypes.cast(b, u8p) for b in bufs])
        lens = (ctypes.c_size_t * max(len(raws), 1))(*[len(r) for r in raws])
        try:
            self._structural_call(
                "zlsx_editor_add_data_validation_list",
                _ffi.lib.zlsx_editor_add_data_validation_list,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                ptrs,
                lens,
                len(raws),
            )
        finally:
            del rk, bufs, ptrs, lens

    def add_data_validation_numeric(
        self,
        sheet_idx: int,
        range_str: str,
        kind: str,
        op: str,
        formula1: str,
        formula2: str | None = None,
    ) -> None:
        """Attach a numeric / date / time / text-length validation to
        ``range_str`` on ``sheet_idx``: ``kind`` one of ``"whole"``,
        ``"decimal"``, ``"date"``, ``"time"``, ``"text_length"``; ``op``
        one of :data:`CF_OPERATORS`; ``formula2`` required iff ``op`` is
        ``"between"`` / ``"not_between"`` — the writer's
        :meth:`SheetWriter.add_data_validation_numeric` spelling. Raises
        :class:`ValueError` on an unknown kind or operator,
        :class:`ZlsxError` ``InvalidDataValidation``."""
        self._sheet_attachments_available()
        kind_code = _DV_WRITER_KIND_CODES.get(kind)
        if kind_code is None:
            raise ValueError(
                f"unknown data validation kind {kind!r}; expected one of "
                f"{sorted(_DV_WRITER_KIND_CODES)}"
            )
        op_code = _DV_WRITER_OP_CODES.get(op)
        if op_code is None:
            raise ValueError(
                f"unknown data validation operator {op!r}; expected one of "
                f"{sorted(_DV_WRITER_OP_CODES)}"
            )
        rp, rn, rk = self._text_arg("range_str", range_str)
        f1p, f1n, f1k = self._text_arg("formula1", formula1)
        if formula2 is None:
            f2p, f2n, f2k = ctypes.POINTER(ctypes.c_ubyte)(), 0, None
        else:
            f2p, f2n, f2k = self._text_arg("formula2", formula2)
        try:
            self._structural_call(
                "zlsx_editor_add_data_validation_numeric",
                _ffi.lib.zlsx_editor_add_data_validation_numeric,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                kind_code,
                op_code,
                f1p,
                f1n,
                f2p,
                f2n,
            )
        finally:
            del rk, f1k, f2k

    def add_data_validation_custom(self, sheet_idx: int, range_str: str, formula: str) -> None:
        """Attach a custom-formula validation to ``range_str`` on
        ``sheet_idx``. Raises :class:`ZlsxError` ``InvalidDataValidation``
        (an empty formula), ``InvalidHyperlinkRange``."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        fp, fn, fk = self._text_arg("formula", formula)
        try:
            self._structural_call(
                "zlsx_editor_add_data_validation_custom",
                _ffi.lib.zlsx_editor_add_data_validation_custom,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                fp,
                fn,
            )
        finally:
            del rk, fk

    def add_conditional_format_cell_is(
        self,
        sheet_idx: int,
        range_str: str,
        op: str,
        formula1: str,
        formula2: str | None,
        dxf_id: int,
    ) -> None:
        """Attach a cellIs conditional-format rule to ``range_str`` on
        ``sheet_idx``: ``op`` one of :data:`CF_OPERATORS`, ``formula2``
        required iff ``op`` is ``"between"`` / ``"not_between"``,
        ``dxf_id`` a slot the workbook's ``<dxfs>`` holds or one
        :meth:`add_dxf` returned for this save. At save the rule lands
        after the sheet's last ``<conditionalFormatting>`` with a
        priority past the highest the sheet spells (``x14`` rules
        counted). Raises :class:`ValueError` on an unknown operator,
        :class:`ZlsxError` ``InvalidDataValidation``, ``UnknownDxfId``."""
        self._sheet_attachments_available()
        op_code = _DV_WRITER_OP_CODES.get(op)
        if op_code is None:
            raise ValueError(
                f"unknown conditional-format operator {op!r}; expected one of "
                f"{sorted(_DV_WRITER_OP_CODES)}"
            )
        rp, rn, rk = self._text_arg("range_str", range_str)
        f1p, f1n, f1k = self._text_arg("formula1", formula1)
        if formula2 is None:
            f2p, f2n, f2k = ctypes.POINTER(ctypes.c_ubyte)(), 0, None
        else:
            f2p, f2n, f2k = self._text_arg("formula2", formula2)
        try:
            self._structural_call(
                "zlsx_editor_add_conditional_format_cell_is",
                _ffi.lib.zlsx_editor_add_conditional_format_cell_is,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                op_code,
                f1p,
                f1n,
                f2p,
                f2n,
                self._u32("dxf_id", dxf_id),
            )
        finally:
            del rk, f1k, f2k

    def add_conditional_format_expression(self, sheet_idx: int, range_str: str, formula: str, dxf_id: int) -> None:
        """Attach an expression conditional-format rule to ``range_str``
        on ``sheet_idx``; statuses as :meth:`add_conditional_format_cell_is`'s."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        fp, fn, fk = self._text_arg("formula", formula)
        try:
            self._structural_call(
                "zlsx_editor_add_conditional_format_expression",
                _ffi.lib.zlsx_editor_add_conditional_format_expression,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                fp,
                fn,
                self._u32("dxf_id", dxf_id),
            )
        finally:
            del rk, fk

    def add_conditional_format_color_scale(
        self,
        sheet_idx: int,
        range_str: str,
        low_color_argb: int,
        mid_color_argb: int | None,
        high_color_argb: int,
    ) -> None:
        """Attach a color scale to ``range_str`` on ``sheet_idx``: three
        stops (min, the 50th percentile, max) when ``mid_color_argb`` is
        given, two otherwise — the writer's spelling."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        try:
            self._structural_call(
                "zlsx_editor_add_conditional_format_color_scale",
                _ffi.lib.zlsx_editor_add_conditional_format_color_scale,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                self._u32("low_color_argb", low_color_argb),
                0 if mid_color_argb is None else 1,
                0 if mid_color_argb is None else self._u32("mid_color_argb", mid_color_argb),
                self._u32("high_color_argb", high_color_argb),
            )
        finally:
            del rk

    def add_conditional_format_data_bar(self, sheet_idx: int, range_str: str, color_argb: int) -> None:
        """Attach a data bar to ``range_str`` on ``sheet_idx``
        (``color_argb`` the bar fill — Excel's default is ``0xFF638EC6``)."""
        self._sheet_attachments_available()
        rp, rn, rk = self._text_arg("range_str", range_str)
        try:
            self._structural_call(
                "zlsx_editor_add_conditional_format_data_bar",
                _ffi.lib.zlsx_editor_add_conditional_format_data_bar,
                self._handle,
                self._u32("sheet_idx", sheet_idx),
                rp,
                rn,
                self._u32("color_argb", color_argb),
            )
        finally:
            del rk

    def mark_recalc_on_load(self) -> None:
        """§5.7.7's mark-only transaction: keep every cached value, set
        ``fullCalcOnLoad="1"``, change nothing else.

        Raises :class:`ZlsxRefusal` ``RecalcRequiresReopen`` — nothing
        mutated — when a structural edit (:meth:`add_sheet`,
        :meth:`insert_row`, :meth:`rename_sheet`, …), an embedding write
        / prune / strip, a :meth:`strip_doc_props` that changed a part,
        or a :meth:`save` that materialized cell writes has installed
        into the live generation since it went live: the
        mark's candidate is built from the archive as opened and cannot
        carry those parts (the recalc-transaction guard; before it the
        wrong order dropped them silently or aborted the process). Mark
        first, or save and re-open. Staged cell writes are not installs:
        ``set_cell`` then this then :meth:`save` lands both, and
        :meth:`save_with_recalc` carries a staged cell itself (the
        save-plan fold)."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_MARK_RECALC:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_mark_recalc_on_load "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        _report, diag = _fresh_report_and_diag()
        rc = _ffi.lib.zlsx_editor_mark_recalc_on_load(
            self._handle, ctypes.byref(diag), self._err, _ERR_BUF_LEN
        )
        try:
            if rc == _ffi.ZLSX_REFUSED:
                raise _refusal_from_diag(diag)
            if rc != _ffi.ZLSX_OK:
                raise ZlsxError(
                    f"zlsx_editor_mark_recalc_on_load: {_decode_err(self._err)}"
                )
        finally:
            _ffi.lib.zlsx_diag_release(ctypes.byref(diag))

    def recalculate(
        self,
        now=None,
        utc_offset_min: int = 0,
        seed: Optional[int] = None,
        mode: str = "excel",
        profile: str = "windows_1252",
        on_unsupported: str = "refuse",
        timeout: Optional[float] = None,
    ) -> RecalcReport:
        """§5.7's in-memory transaction: recalculate every formula cell
        and swap the result in as the final operation. On refusal
        (:class:`ZlsxFormulaRefusal`), timeout (:class:`TimeoutError`,
        observed pre-commit only) or Ctrl-C the workbook is exactly as
        it was. ``RecalcRequiresReopen`` (:class:`ZlsxRefusal`, no
        plane) refuses when a mutator has installed into the live
        generation since it went live — :meth:`mark_recalc_on_load`'s
        rule — and the run would build a candidate; a workbook with
        nothing to recalculate builds none and stays legal."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_RECALC:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_recalculate "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        token = _new_cancel_token(self._err)
        try:
            run = _build_run(now, utc_offset_min, seed, mode, profile, "da",
                             on_unsupported, timeout, token)
            report, diag = _fresh_report_and_diag()

            def invoke():
                return _ffi.lib.zlsx_editor_recalculate(
                    self._handle, ctypes.byref(run), ctypes.byref(report),
                    ctypes.byref(diag), self._err, _ERR_BUF_LEN,
                )

            return _drive_recalc("zlsx_editor_recalculate", invoke, token,
                                 timeout, report, diag, self._err)
        finally:
            if token is not None:
                _ffi.lib.zlsx_cancel_token_free(token)

    def save_with_recalc(
        self,
        path: Union[str, Path],
        now=None,
        utc_offset_min: int = 0,
        seed: Optional[int] = None,
        mode: str = "excel",
        profile: str = "windows_1252",
        on_unsupported: str = "refuse",
        timeout: Optional[float] = None,
    ) -> RecalcReport:
        """§5.7.9's atomic file transaction: recalculate, write, rename,
        then swap in memory. Any pre-commit failure — refusal, timeout,
        Ctrl-C, I/O error — leaves the destination's prior bytes (or its
        absence) AND this editor's memory untouched (the candidate arm's
        promise; the arm with nothing to recalculate is a plain save,
        whose failure leaves the plans applied in memory). A cancellation that
        lands post-commit returns normally with
        ``report.cancelled_late=True``. A directory fsync failing after
        the rename is ``report.durability_warning``, never an error.
        ``RecalcRequiresReopen`` (:class:`ZlsxRefusal`, no plane) is one
        of the pre-commit refusals: a mutator installed into the live
        generation since it went live (:meth:`mark_recalc_on_load`'s
        rule) and the run would build a candidate; a workbook with
        nothing to recalculate writes the live store's parts, installs
        carried — not refused. The file is the plain save plus the
        recalc (the save-plan fold): a staged :meth:`set_cell` or
        :meth:`set_cell_style` on any sheet, the registrations of
        :meth:`add_style` / :meth:`add_dxf` / :meth:`intern_num_fmt`,
        and the staged defined names :meth:`set_embeddings`
        leaves (its recovery carrier), go into the candidate and are
        drained from the editor at the swap — a failure before the
        rename leaves them staged; the arm with nothing to recalculate
        applies them to the live store as :meth:`save` does. What
        either arm materialized is a save's install: the next transaction
        on this editor that would build a candidate raises
        :class:`ZlsxRefusal` ``RecalcRequiresReopen`` — save and re-open,
        as after :meth:`save` (a workbook with nothing to recalculate
        keeps its plain-save arm); a transaction after one that carried
        nothing is legal and re-derives the earlier run's patches from
        the archive as opened (the recorded revert — one transaction per
        open, or save and re-open between two). A pivot cache a staged
        write lands in takes the refresh marker alone. Appended rows (:meth:`append_rows`) stay refused
        (``SheetHasUnsavedAppends``): the run cannot read them. Over an
        embedding write's install the verdict is
        ``RecalcRequiresReopen``."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_SAVE_WITH_RECALC:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_save_with_recalc "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        pbytes = str(path).encode("utf-8")
        token = _new_cancel_token(self._err)
        try:
            run = _build_run(now, utc_offset_min, seed, mode, profile, "da",
                             on_unsupported, timeout, token)
            report, diag = _fresh_report_and_diag()
            pptr, pkeep = _path_as_ubyte(pbytes)

            def invoke():
                return _ffi.lib.zlsx_editor_save_with_recalc(
                    self._handle, pptr, len(pbytes), ctypes.byref(run),
                    ctypes.byref(report), ctypes.byref(diag),
                    self._err, _ERR_BUF_LEN,
                )

            result = _drive_recalc("zlsx_editor_save_with_recalc", invoke,
                                   token, timeout, report, diag, self._err)
            del pkeep
            return result
        finally:
            if token is not None:
                _ffi.lib.zlsx_cancel_token_free(token)

    def evaluate(
        self,
        formula: str,
        sheet: int = 0,
        anchor: Optional[Tuple[int, int]] = None,
        dialect: str = "da",
        now=None,
        utc_offset_min: int = 0,
        seed: Optional[int] = None,
        mode: str = "excel",
        profile: str = "windows_1252",
        timeout: Optional[float] = None,
    ) -> EvalResult:
        """Standalone cache-based evaluation (M6 semantics): the
        workbook is byte-identical before and after; eval never
        commits. ``anchor`` is ``(row, col)`` with row 1-based and col
        0-based; without one, site-dependent formulas refuse.
        ``.value`` is ``float``/``str``/``bool``, an
        :class:`ExcelError` (a successful *result*, plane 1), or a
        :class:`Matrix`; ``.resolved`` echoes the exact context, so a
        defaulted volatile evaluation is reproducible by replay."""
        if not self._handle:
            raise ZlsxError("editor is closed")
        if not _ffi._HAS_EVAL:
            raise RuntimeError(
                "loaded libzlsx does not expose zlsx_editor_evaluate "
                "(requires 0.8.0+); upgrade libzlsx"
            )
        fbytes = formula.encode("utf-8")
        fptr, fkeep = _path_as_ubyte(fbytes) if fbytes else (None, None)
        anchor_row = 0
        anchor_col = 0
        if anchor is not None:
            anchor_row, anchor_col = int(anchor[0]), int(anchor[1])
            if anchor_row < 1:
                raise ValueError("anchor row is 1-based and must be >= 1")
        token = _new_cancel_token(self._err)
        try:
            run = _build_run(now, utc_offset_min, seed, mode, profile, dialect,
                             "refuse", timeout, token)
            val = _ffi.ValueV1()
            val.struct_size = ctypes.sizeof(_ffi.ValueV1)
            res = _ffi.ResolvedV1()
            res.struct_size = ctypes.sizeof(_ffi.ResolvedV1)
            diag = _ffi.DiagV1()
            diag.struct_size = ctypes.sizeof(_ffi.DiagV1)

            def invoke():
                return _ffi.lib.zlsx_editor_evaluate(
                    self._handle, fptr, len(fbytes), int(sheet),
                    anchor_row, anchor_col, ctypes.byref(run),
                    ctypes.byref(val), ctypes.byref(res), ctypes.byref(diag),
                    self._err, _ERR_BUF_LEN,
                )

            rc, interrupted = _invoke_cancellable(invoke, token)
            try:
                if rc == _ffi.ZLSX_CANCELLED:
                    if interrupted:
                        raise KeyboardInterrupt
                    raise TimeoutError(
                        f"zlsx_editor_evaluate: cancelled (timeout={timeout}s)"
                    )
                if rc == _ffi.ZLSX_REFUSED:
                    raise _refusal_from_diag(diag)
                if rc != _ffi.ZLSX_OK:
                    raise ZlsxError(
                        f"zlsx_editor_evaluate: {_decode_err(self._err)}"
                    )
                payload = (
                    ctypes.string_at(val.payload, val.payload_len)
                    if val.payload_len
                    else b""
                )

                def elem_to_py(e):
                    if e.tag == 0:
                        return float(e.num)
                    if e.tag == 2:
                        return e.num != 0
                    text = payload[e.payload_off : e.payload_off + e.payload_len].decode("utf-8")
                    if e.tag == 3:
                        return ExcelError(text)
                    return text

                if val.is_matrix:
                    cells = [
                        [elem_to_py(val.elems[r * val.cols + c]) for c in range(val.cols)]
                        for r in range(val.rows)
                    ]
                    value = Matrix(rows=val.rows, cols=val.cols, cells=cells)
                else:
                    value = elem_to_py(val.elems[0])
                return EvalResult(value=value, resolved=_decode_resolved(res, anchor))
            finally:
                _ffi.lib.zlsx_value_release(ctypes.byref(val))
                _ffi.lib.zlsx_diag_release(ctypes.byref(diag))
                del fkeep
        finally:
            if token is not None:
                _ffi.lib.zlsx_cancel_token_free(token)

    def close(self) -> None:
        if self._handle:
            _ffi.lib.zlsx_editor_close(self._handle)
            self._handle = None

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()

    def __del__(self):
        # Match Book/Writer: the underlying allocation (full source
        # buffer + entry table + buffered appends) can be sizeable.
        # Best-effort finalize — the C ABI is reentrant-safe and
        # null-tolerant, so a partially-initialized handle (e.g.
        # init raised after _handle was set) still cleans up.
        try:
            self.close()
        except Exception:
            pass


def edit(path: Union[str, Path]) -> Editor:
    """Open an existing xlsx for load-modify-save mutation. See
    :class:`Editor` for the full contract."""
    return Editor(path)


def pivots(path: Union[str, Path]) -> list[dict]:
    """The pivot graph of the workbook at ``path`` — :meth:`Editor.pivots`
    over a fresh editor, closed before returning."""
    with Editor(path) as ed:
        return ed.pivots()


def defined_names(path: Union[str, Path]) -> list[dict]:
    """The defined names of the workbook at ``path`` —
    :meth:`Editor.defined_names` over a fresh editor, closed before
    returning."""
    with Editor(path) as ed:
        return ed.defined_names()


def conditional_formats(path: Union[str, Path]) -> list[dict]:
    """The conditional-format rules of the workbook at ``path`` —
    :meth:`Editor.conditional_formats` over a fresh editor, closed
    before returning."""
    with Editor(path) as ed:
        return ed.conditional_formats()


def anchors(path: Union[str, Path]) -> list[dict]:
    """The anchored images and charts of the workbook at ``path`` —
    :meth:`Editor.anchors` over a fresh editor, closed before
    returning."""
    with Editor(path) as ed:
        return ed.anchors()


def sheet_props(path: Union[str, Path]) -> list[dict]:
    """Every sheet's panes and extent of the workbook at ``path`` —
    :meth:`Editor.sheet_props` over a fresh editor, closed before
    returning."""
    with Editor(path) as ed:
        return ed.sheet_props()


def calc_props(path: Union[str, Path]) -> dict:
    """The calculation properties of the workbook at ``path`` —
    :meth:`Editor.calc_props` over a fresh editor, closed before
    returning."""
    with Editor(path) as ed:
        return ed.calc_props()


# ─── Embeddings (E5) ─────────────────────────────────────────────────
#
# Semantic vectors stored inside the .xlsx, read back with their
# provenance. The API's shape is dictated by a measured fact: some
# spreadsheet applications rebuild the archive on save and delete the
# vector parts outright. A ~200-byte recovery record survives that in
# most of them, so a workbook which lost its vectors can still say what
# it held.
#
# Hence three states, not two. `vectors()` raising on a stripped
# workbook is deliberate — returning an empty array would recreate
# exactly the silent-nothing this design exists to prevent.
#
# ── The Numbers exception (measured 2026-07-27, Numbers 15.3) ────────
#
# Apple Numbers erases the recovery record too. It strips 5 of the 6
# carriers tested; the only survivor is cell data, which is visible to
# the user and therefore not where the record lives.
#
# So a workbook exported from Numbers reports `absent`, NOT `stripped`.
# It is indistinguishable from one that never had embeddings, and no
# amount of reader-side effort recovers it. This is a property of how
# Numbers exports — it rebuilds the file from its own document model, so
# only what that model represents survives — not something the binding
# can detect or work around.
#
# Practical consequence for callers: `absent` means "no embeddings
# here", not "never had any". If a pipeline needs to distinguish those,
# it has to track expectations outside the workbook.
#
# See docs/plans/emb-4b-carrier-matrix.md for the measurement.


class EmbeddingsStripped(ZlsxError):
    """Vectors were deleted by some tool; provenance survived.

    Raised by :meth:`Embeddings.vectors` and :meth:`Embeddings.hashes`.
    The workbook still knows its model, dimension, dtype and covered
    ranges — read them off the :class:`Embeddings` object and re-embed
    from source.

    .. note::
       This is the *recoverable* loss. Apple Numbers erases the
       recovery record along with the vectors, so a Numbers export
       reports ``absent`` and never raises this. See the module notes.
    """


@dataclass(frozen=True)
class Coverage:
    """One embedded range within a workbook.

    ``rows`` is the vector count, available whether or not the vectors
    themselves survived.
    """

    id: str
    sheet: str
    range: str
    rows: int


class Embeddings:
    """Embedding set of a workbook, in one of three states.

    Use as a context manager::

        with zlsx.embeddings("report.xlsx") as emb:
            if emb.present:
                vecs = emb.vectors("title")          # (rows, dim) float32
                live = vecs[emb.valid_mask("title")]  # drop deleted rows
            elif emb.stripped:
                print("stripped by a tool; was", emb.model, emb.coverages)
            else:
                print("no embeddings")

    ``present`` / ``stripped`` / ``absent`` are mutually exclusive.
    ``model``, ``dim``, ``dtype`` and ``coverages`` are populated for
    both ``present`` and ``stripped`` — recovering them after a strip is
    the entire point of the recovery record.

    .. warning::
       ``absent`` does **not** prove the workbook never had embeddings.
       Apple Numbers strips the recovery record along with the vectors
       (measured on 15.3), so a Numbers export is indistinguishable from
       a workbook that never had any. Pipelines that must tell those
       apart have to track the expectation outside the file.
    """

    __slots__ = ("_h", "_state", "_closed")

    def __init__(self, path: str | os.PathLike[str]) -> None:
        if not _ffi._HAS_EMB:
            raise ZlsxError(
                "libzlsx is too old for the embeddings API "
                "(zlsx_emb_open missing); rebuild or upgrade the library"
            )
        err = ctypes.create_string_buffer(256)
        h = _ffi.lib.zlsx_emb_open(str(path).encode(), err, len(err))
        if not h:
            raise ZlsxError(err.value.decode() or "failed to open workbook")
        self._h = h
        self._closed = False
        self._state = _ffi.lib.zlsx_emb_state(h)

    # ── lifecycle ────────────────────────────────────────────────────

    def close(self) -> None:
        if not self._closed:
            _ffi.lib.zlsx_emb_close(self._h)
            self._closed = True

    def __enter__(self) -> Embeddings:
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            pass

    def _check(self) -> None:
        if self._closed:
            raise ZlsxError("Embeddings handle is closed")

    # ── state ────────────────────────────────────────────────────────

    @property
    def present(self) -> bool:
        """Vectors are available."""
        return self._state == _ffi.ZLSX_EMB_PRESENT

    @property
    def stripped(self) -> bool:
        """Vectors were deleted by a tool; provenance recovered."""
        return self._state == _ffi.ZLSX_EMB_STRIPPED

    @property
    def absent(self) -> bool:
        """No embeddings and no recovery record.

        Usually means the workbook never had any — but also what a
        Numbers export looks like, because Numbers erases the record
        too. The two cases are not distinguishable from the file.
        """
        return self._state == _ffi.ZLSX_EMB_ABSENT

    @property
    def state(self) -> str:
        return {
            _ffi.ZLSX_EMB_PRESENT: "present",
            _ffi.ZLSX_EMB_STRIPPED: "stripped",
        }.get(self._state, "absent")

    # ── provenance (present or stripped) ─────────────────────────────

    def _str(self, fn, *args: object) -> str:
        self._check()
        n = fn(self._h, *args, None, 0)
        if n == 0:
            return ""
        buf = ctypes.create_string_buffer(n + 1)
        fn(self._h, *args, buf, len(buf))
        return buf.value.decode()

    @property
    def model(self) -> str:
        return self._str(_ffi.lib.zlsx_emb_model)

    @property
    def dim(self) -> int:
        self._check()
        return int(_ffi.lib.zlsx_emb_dim(self._h))

    @property
    def dtype(self) -> str:
        return self._str(_ffi.lib.zlsx_emb_dtype)

    @property
    def coverages(self) -> list[Coverage]:
        self._check()
        n = _ffi.lib.zlsx_emb_coverage_count(self._h)
        out: list[Coverage] = []
        for i in range(n):
            out.append(
                Coverage(
                    id=self._str(_ffi.lib.zlsx_emb_coverage_id, i),
                    sheet=self._str(_ffi.lib.zlsx_emb_coverage_sheet, i),
                    range=self._str(_ffi.lib.zlsx_emb_coverage_range, i),
                    rows=int(_ffi.lib.zlsx_emb_coverage_rows(self._h, i)),
                )
            )
        return out

    # ── stripped-only ────────────────────────────────────────────────

    @property
    def digest(self) -> int | None:
        """Content fingerprint at embed time, or ``None`` unless stripped.

        Recomputable from the current cells, so an equal digest means the
        covered content has not drifted and a re-embed reproduces the
        same vectors.
        """
        self._check()
        if not self.stripped:
            return None
        return int(_ffi.lib.zlsx_emb_digest(self._h))

    @property
    def carrier(self) -> str | None:
        """Which carrier the record survived in, or ``None`` unless stripped."""
        self._check()
        if not self.stripped:
            return None
        c = _ffi.lib.zlsx_emb_carrier(self._h)
        return {
            _ffi.ZLSX_EMB_CARRIER_DOC_PROPS: "doc_props",
            _ffi.ZLSX_EMB_CARRIER_CELL_DATA: "cell_data",
        }.get(c, "defined_name")

    # ── vectors (present only) ───────────────────────────────────────

    def _coverage_index(self, coverage: str | int) -> tuple[int, int]:
        covs = self.coverages
        if isinstance(coverage, int):
            if not 0 <= coverage < len(covs):
                raise IndexError(f"coverage index {coverage} out of range")
            return coverage, covs[coverage].rows
        for i, c in enumerate(covs):
            if c.id == coverage:
                return i, c.rows
        raise KeyError(f"no coverage named {coverage!r}")

    def _require_present(self) -> None:
        if self.stripped:
            raise EmbeddingsStripped(
                f"vectors were stripped by another tool; the workbook recorded "
                f"model={self.model!r} dim={self.dim} dtype={self.dtype!r} "
                f"over {len(self.coverages)} coverage(s). Re-embed from source."
            )
        if self.absent:
            raise ZlsxError("this workbook has no embeddings")

    def vectors(self, coverage: str | int = 0):
        """Vectors for ``coverage`` as a ``(rows, dim)`` float32 array.

        Requires NumPy. Raises :class:`EmbeddingsStripped` when the
        vectors were deleted — the provenance is still readable off this
        object, and an empty array would hide that.

        Decoding happens in Zig: one FFI call per coverage rather than
        per row, and each dtype's layout has exactly one implementation.
        """
        import numpy as np

        self._check()
        self._require_present()
        i, rows = self._coverage_index(coverage)
        dim = self.dim
        out = np.empty(rows * dim, dtype=np.float32)
        rc = _ffi.lib.zlsx_emb_vectors(
            self._h,
            i,
            out.ctypes.data_as(ctypes.POINTER(ctypes.c_float)),
            out.size,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_emb_vectors failed (rc={rc})")
        return out.reshape(rows, dim)

    def hashes(self, coverage: str | int = 0):
        """Per-row content hashes for ``coverage`` as a uint64 array."""
        import numpy as np

        self._check()
        self._require_present()
        i, rows = self._coverage_index(coverage)
        out = np.empty(rows, dtype=np.uint64)
        rc = _ffi.lib.zlsx_emb_hashes(
            self._h,
            i,
            out.ctypes.data_as(ctypes.POINTER(ctypes.c_uint64)),
            out.size,
        )
        if rc != 0:
            raise ZlsxError(f"zlsx_emb_hashes failed (rc={rc})")
        return out

    def valid_mask(self, coverage: str | int = 0):
        """Boolean mask, False where the row was deleted (tombstoned).

        A deleted row keeps its slot in the vector array so indices stay
        aligned with the covered range; its hash is the tombstone
        sentinel. Mask before using the vectors::

            v = emb.vectors("title")[emb.valid_mask("title")]
        """
        import numpy as np

        tomb = np.uint64(_ffi.lib.zlsx_emb_tombstone())
        return self.hashes(coverage) != tomb

    def __repr__(self) -> str:
        if self._closed:
            return "<Embeddings closed>"
        if self.absent:
            return "<Embeddings absent>"
        return (
            f"<Embeddings {self.state} model={self.model!r} dim={self.dim} "
            f"dtype={self.dtype!r} coverages={len(self.coverages)}>"
        )


def embeddings(path: str | os.PathLike[str]) -> Embeddings:
    """Open a workbook's embedding set. See :class:`Embeddings`."""
    return Embeddings(path)
