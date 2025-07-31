from __future__ import annotations

from typing import TYPE_CHECKING

from docx.oxml.textbox import CT_Wsp
from docx.shared import Length, RGBColor, StoryChild
from docx.text.paragraph import ParagraphStyle

if TYPE_CHECKING:
    from docx.oxml.shape import CT_Anchor
    from docx.shared import t
    from docx.text.paragraph import Paragraph


class Textbox(StoryChild):
    """Proxy for a DrawingML textbox element, providing access to textbox properties and content."""

    def __init__(self, wsp: CT_Wsp, parent: t.ProvidesStoryPart, anchor: CT_Anchor):
        super().__init__(parent)
        self._wsp = wsp
        self._anchor = anchor

    @property
    def paragraphs(self) -> list[Paragraph]:
        from docx.text.paragraph import Paragraph

        return [Paragraph(p, self._parent) for p in self._wsp.p_lst]

    def _add_paragraph(self) -> Paragraph:
        from docx.text.paragraph import Paragraph

        return Paragraph(self._wsp.add_p(), self)

    def add_paragraph(self, text: str | None = None, style: str | ParagraphStyle | None = None):
        paragraph = self._add_paragraph()
        if text:
            paragraph.add_run(text)
        if style is not None:
            paragraph.style = style
        return paragraph

    def add_table(self, rows: int, cols: int, width: Length):
        from docx.table import Table

        tbl = self._wsp.add_tbl(rows, cols, width)
        return Table(tbl, self)

    def clear(self):
        """Remove all paragraphs from the textbox."""
        self._wsp.clear_content()

    @property
    def fill(self) -> RGBColor | None:
        return self._wsp.fill

    @fill.setter
    def fill(self, color: RGBColor | None):
        self._wsp.fill = color

    @property
    def alpha(self) -> float | None:
        return self._wsp.alpha

    @alpha.setter
    def alpha(self, a: float | None):
        self._wsp.alpha = a
