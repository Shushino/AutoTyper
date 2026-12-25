"""Immutable source plan for experimental COM-assisted visible Word typing."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import TypeAlias


@dataclass(frozen=True, slots=True)
class HybridRun:
    """One immutable hybrid typing run; superscript wins over subscript."""

    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_name: str | None = None
    font_size: float | None = None
    font_color: int | None = None
    superscript: bool = False
    subscript: bool = False
    strikethrough: bool = False
    kerning: float | None = None
    ligatures: int | None = None
    layout_span: int = 0

    def __post_init__(self) -> None:
        if self.superscript and self.subscript:
            object.__setattr__(self, "subscript", False)


@dataclass(frozen=True, slots=True)
class PicturePlacement:
    horizontal: str
    vertical: str
    left: int
    top: int
    wrap: str
    side: str
    distances: tuple[int, ...]
    overlap: bool
    locked: bool


@dataclass(frozen=True, slots=True)
class HybridInlineImage:
    """One embedded picture, inline unless it has a floating placement.

    The bytes are retained in the plan so a converted legacy ``.doc`` can be
    safely disposed of before a live run finishes.  ``width_emu`` and
    ``height_emu`` are the OOXML ``wp:extent`` values.
    """

    media_name: str
    image_data: bytes
    width_emu: int
    height_emu: int
    placement: PicturePlacement | None = None


@dataclass(frozen=True, slots=True)
class HybridListSpec:
    kind: str  # "bullet" or "number"
    group_id: int
    # Explicit start value for numbered numPr lists; None keeps the legacy
    # restart-at-1 application used by style-name lists.
    start_number: int | None = None


@dataclass(frozen=True, slots=True)
class HybridPageBreak:
    """Manual page boundary inside a paragraph."""


@dataclass(frozen=True, slots=True)
class HybridTOC:
    first_level: int = 1
    last_level: int = 3
    hyperlinks: bool = True
    hide_web_page_numbers: bool = False
    use_outline_levels: bool = False


@dataclass(frozen=True, slots=True)
class HybridParagraph:
    runs: tuple[HybridRun | HybridInlineImage | HybridPageBreak, ...]
    style_name: str | None = None
    alignment: int | None = None
    left_indent: float | None = None
    first_line_indent: float | None = None
    line_spacing: float | None = None
    line_spacing_multiple: float | None = None
    list_spec: HybridListSpec | None = None
    page_break_before: bool | None = None
    space_before: float | None = None
    space_after: float | None = None
    right_indent: float | None = None
    keep_next: bool | None = None
    keep_together: bool | None = None
    mark: HybridRun | None = None


@dataclass(frozen=True, slots=True)
class HybridCell:
    paragraphs: tuple[HybridParagraph, ...]
    vertical_alignment: int | None = None


@dataclass(frozen=True, slots=True)
class HybridTable:
    rows: tuple[tuple[HybridCell, ...], ...]
    column_widths: tuple[float | None, ...] = ()
    alignment: int | None = None
    fixed_width: bool = False
    keep_rows: tuple[bool, ...] = ()


@dataclass(frozen=True, slots=True)
class HybridUnsupported:
    kind: str
    detail: str


HybridBlock: TypeAlias = HybridParagraph | HybridTable | HybridTOC


@dataclass(frozen=True, slots=True)
class PageLayout:
    width: float
    height: float
    top: float
    bottom: float
    left: float
    right: float


@dataclass(frozen=True, slots=True)
class PageField(HybridRun):
    """A native PAGE, NUMPAGES or SECTIONPAGES field, never cached text."""
    kind: str = "PAGE"
    number_format: str = ""


@dataclass(frozen=True, slots=True)
class PageStory:
    location: str
    variant: str
    paragraphs: tuple[HybridParagraph, ...]


@dataclass(frozen=True, slots=True)
class PageStories:
    items: tuple[PageStory, ...]
    first_page: bool
    even_pages: bool
    header_distance: float | None
    footer_distance: float | None
    start: int | None
    numbering: str

    @property
    def field_count(self):
        return sum(isinstance(run, PageField) for story in self.items
                   for paragraph in story.paragraphs for run in paragraph.runs)


@dataclass(frozen=True, slots=True)
class HybridDocumentPlan:
    source_path: Path
    blocks: tuple[HybridBlock, ...]
    unsupported: tuple[HybridUnsupported, ...] = ()
    warnings: tuple[HybridUnsupported, ...] = ()
    layout: PageLayout | None = None
    stories: PageStories | None = None

    @property
    def page_break_count(self) -> int:
        return sum(bool(p.page_break_before) + sum(isinstance(r, HybridPageBreak) for r in p.runs)
                   for p in _iter_paragraphs(self.blocks))

    @property
    def toc_count(self) -> int:
        return sum(isinstance(block, HybridTOC) for block in self.blocks)

    @property
    def paragraph_count(self) -> int:
        return sum(isinstance(block, HybridParagraph) for block in self.blocks)

    @property
    def table_count(self) -> int:
        return sum(isinstance(block, HybridTable) for block in self.blocks)

    @property
    def cell_count(self) -> int:
        return sum(len(row) for block in self.blocks if isinstance(block, HybridTable) for row in block.rows)

    @property
    def run_count(self) -> int:
        return sum(
            sum(isinstance(item, HybridRun) for item in paragraph.runs)
            for paragraph in _iter_paragraphs(self.blocks)
        )

    @property
    def image_count(self) -> int:
        return sum(
            sum(isinstance(item, HybridInlineImage) and item.placement is None for item in paragraph.runs)
            for paragraph in _iter_paragraphs(self.blocks)
        )

    @property
    def floating_count(self) -> int:
        return sum(isinstance(item, HybridInlineImage) and item.placement is not None
                   for p in _iter_paragraphs(self.blocks) for item in p.runs)

    @property
    def list_count(self) -> int:
        return sum(paragraph.list_spec is not None for paragraph in _iter_paragraphs(self.blocks))

    def require_supported(self) -> None:
        if self.unsupported:
            details = "; ".join(f"{item.kind}: {item.detail}" for item in self.unsupported)
            raise ValueError(f"Hybrid mode cannot safely reproduce this DOCX: {details}")


def _iter_paragraphs(blocks: tuple[HybridBlock, ...]):
    for block in blocks:
        if isinstance(block, HybridParagraph):
            yield block
        elif isinstance(block, HybridTable):
            for row in block.rows:
                for cell in row:
                    yield from cell.paragraphs
