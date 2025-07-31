from __future__ import annotations

from typing import TYPE_CHECKING, Callable, cast

from docx.oxml.ns import nsdecls
from docx.oxml.parser import parse_xml
from docx.oxml.shape import CT_NoFill
from docx.oxml.simpletypes import ST_Coordinate, XsdString
from docx.oxml.table import CT_Tbl
from docx.oxml.xmlchemy import (
    BaseOxmlElement,
    Choice,
    OneAndOnlyOne,
    OptionalAttribute,
    ZeroOrMore,
    ZeroOrOne,
    ZeroOrOneChoice,
)
from docx.shared import Length, RGBColor

if TYPE_CHECKING:
    from docx.oxml.shape import (
        CT_Ln,
        CT_NoAutoFit,
        CT_NormAutoFit,
        CT_PresetGeometry2D,
        CT_SolidFill,
        CT_SpAutoFit,
        CT_Transform2D,
    )
    from docx.oxml.text.paragraph import CT_P


class CT_BodyPr(BaseOxmlElement):
    """``<wps:bodyPr>`` element, body properties for textbox."""

    rot: int | None = OptionalAttribute("rot", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    spcFirstLastPara: str | None = OptionalAttribute("spcFirstLastPara", XsdString)  # pyright: ignore[reportAssignmentType]
    vertOverflow: str | None = OptionalAttribute("vertOverflow", XsdString)  # pyright: ignore[reportAssignmentType]
    horzOverflow: str | None = OptionalAttribute("horzOverflow", XsdString)  # pyright: ignore[reportAssignmentType]
    vert: str | None = OptionalAttribute("vert", XsdString)  # pyright: ignore[reportAssignmentType]
    wrap: str | None = OptionalAttribute("wrap", XsdString)  # pyright: ignore[reportAssignmentType]
    lIns: int | None = OptionalAttribute("lIns", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    tIns: int | None = OptionalAttribute("tIns", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    rIns: int | None = OptionalAttribute("rIns", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    bIns: int | None = OptionalAttribute("bIns", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    numCol: int | None = OptionalAttribute("numCol", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    spcCol: int | None = OptionalAttribute("spcCol", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    rtlCol: str | None = OptionalAttribute("rtlCol", XsdString)  # pyright: ignore[reportAssignmentType]
    fromWordArt: str | None = OptionalAttribute("fromWordArt", XsdString)  # pyright: ignore[reportAssignmentType]
    anchor: str | None = OptionalAttribute("anchor", XsdString)  # pyright: ignore[reportAssignmentType]
    anchorCtr: str | None = OptionalAttribute("anchorCtr", XsdString)  # pyright: ignore[reportAssignmentType]
    forceAA: str | None = OptionalAttribute("forceAA", XsdString)  # pyright: ignore[reportAssignmentType]
    compatLnSpc: str | None = OptionalAttribute("compatLnSpc", XsdString)  # pyright: ignore[reportAssignmentType]

    noAutoFit: CT_NoAutoFit = ZeroOrOne("a:noAutoFit")  # pyright: ignore[reportAssignmentType]
    normAutoFit: CT_NormAutoFit = ZeroOrOne("a:normAutoFit")  # pyright: ignore[reportAssignmentType]
    spAutoFit: CT_SpAutoFit = ZeroOrOne("a:spAutoFit ")  # pyright: ignore[reportAssignmentType]


class CT_CNvSpPr(BaseOxmlElement):
    """``<wps:cNvSpPr>`` element, non-visual drawing properties for shapes."""

    txBox: str | None = OptionalAttribute("txBox", XsdString)  # pyright: ignore[reportAssignmentType]


class CT_TxbxContent(BaseOxmlElement):
    """``<w:txbxContent>`` element, contains the textbox content (paragraphs, etc.)."""

    _insert_tbl: Callable[[CT_Tbl], CT_Tbl]
    tbl_lst: list[CT_Tbl]
    tbl = ZeroOrMore("w:tbl")

    add_p: Callable[[], CT_P]
    p_lst: list[CT_P]
    p = ZeroOrMore("w:p")

    def clear_content(self):
        """Remove all content child elements from this <w:body> element.

        Leave the <w:sectPr> element if it is present.
        """
        for content_elm in self.xpath("./*"):
            self.remove(content_elm)

    # @property
    # def inner_content_elements(self) -> List[CT_P | CT_Tbl]:
    #     """Generate all `w:p` and `w:tbl` elements in this document-body.

    #     Elements appear in document order. Elements shaded by nesting in a `w:ins` or
    #     other "wrapper" element will not be included.
    #     """
    #     return self.xpath("./w:p | ./w:tbl")


class CT_WpsShapeProperties(BaseOxmlElement):
    """``<wps:spPr>`` element, shape properties for word processing shapes."""

    # Type declarations for methods added by metaclass
    get_or_add_xfrm: Callable[[], CT_Transform2D]

    # Fill choice methods
    get_or_change_to_solidFill: Callable[[], CT_SolidFill]
    get_or_change_to_noFill: Callable[[], CT_NoFill]
    _remove_fillChoice: Callable[[], None]

    xfrm: CT_Transform2D | None = ZeroOrOne("a:xfrm")  # pyright: ignore[reportAssignmentType]
    prstGeom: CT_PresetGeometry2D | None = ZeroOrOne("a:prstGeom")  # pyright: ignore[reportAssignmentType]
    ln: CT_Ln | None = ZeroOrOne("a:ln")  # pyright: ignore[reportAssignmentType]

    solidFill: CT_SolidFill | None
    noFill: CT_NoFill | None

    # Fill choice group - solidFill and noFill are mutually exclusive
    fillChoice = ZeroOrOneChoice((Choice("a:solidFill"), Choice("a:noFill")), successors=("a:ln",))


class CT_WpsTxbx(BaseOxmlElement):
    """``<wps:txbx>`` element, textbox container for word processing shapes."""

    txbxContent: CT_TxbxContent = OneAndOnlyOne("w:txbxContent")  # pyright: ignore[reportAssignmentType]


class CT_Wsp(BaseOxmlElement):
    """``<wps:wsp>`` element, word processing shape."""

    cNvSpPr: CT_CNvSpPr = OneAndOnlyOne("wps:cNvSpPr")  # pyright: ignore[reportAssignmentType]
    spPr: CT_WpsShapeProperties = OneAndOnlyOne("wps:spPr")  # pyright: ignore[reportAssignmentType]
    txbx: CT_WpsTxbx = OneAndOnlyOne("wps:txbx")  # pyright: ignore[reportAssignmentType]
    bodyPr: CT_BodyPr = OneAndOnlyOne("wps:bodyPr")  # pyright: ignore[reportAssignmentType]

    @classmethod
    def new(
        cls,
        x: Length | None = None,
        y: Length | None = None,
        cx: Length | None = None,
        cy: Length | None = None,
    ) -> CT_Wsp:
        """Create a new word processing shape for textbox."""
        wsp = cast(CT_Wsp, parse_xml(cls._wsp_xml()))
        xfrm = wsp.spPr.get_or_add_xfrm()
        off = xfrm.get_or_add_off()
        if x is not None:
            off.x = x
        if y is not None:
            off.y = y
        ext = xfrm.get_or_add_ext()
        if cx is not None:
            ext.cx = cx
        if cy is not None:
            ext.cy = cy

        return wsp

    @classmethod
    def _wsp_xml(cls):
        return (
            "<wps:wsp %s>\n"
            '  <wps:cNvSpPr txBox="1"/>\n'
            "  <wps:spPr>\n"
            "    <a:xfrm>\n"
            '      <a:off x="0" y="0"/>\n'
            '      <a:ext cx="0" cy="0"/>\n'
            "    </a:xfrm>\n"
            '    <a:prstGeom prst="rect">\n'
            "      <a:avLst/>\n"
            "    </a:prstGeom>\n"
            # "    <a:solidFill>\n"
            # '      <a:schemeClr val="lt1"/>\n'
            # "    </a:solidFill>\n"
            "    <a:noFill/>\n"
            '    <a:ln w="6350">\n'
            "      <a:noFill/>\n"
            "    </a:ln>\n"
            "  </wps:spPr>\n"
            "  <wps:txbx>\n"
            "    <w:txbxContent/>\n"
            "  </wps:txbx>\n"
            '  <wps:bodyPr rot="0" spcFirstLastPara="0" vertOverflow="overflow" horzOverflow="overflow" vert="horz" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" numCol="1" spcCol="0" rtlCol="0" fromWordArt="0" anchor="t" anchorCtr="0" forceAA="0" compatLnSpc="1">\n'  # noqa: E501
            "    <a:spAutoFit/>\n"
            "  </wps:bodyPr>\n"
            "</wps:wsp>" % nsdecls("wps", "a", "w")
        )

    @property
    def fill(self) -> RGBColor | None:
        solidFill = self.spPr.solidFill
        if solidFill is None:
            return None
        srgb_clr = solidFill.srgbClr
        if srgb_clr is None:
            return None
        return srgb_clr.val

    @fill.setter
    def fill(self, color: RGBColor | None):
        if color is None:
            self.spPr.get_or_change_to_noFill()
            return
        solid_fill = self.spPr.get_or_change_to_solidFill()
        srgb_clr = solid_fill.get_or_add_srgbClr()
        srgb_clr.val = color

    @property
    def alpha(self) -> float | None:
        solidFill = self.spPr.solidFill
        if solidFill is None:
            return None

        srgb_clr = solidFill.srgbClr
        if srgb_clr is None:
            return None

        alpha = srgb_clr.alpha
        if alpha is None:
            return None

        return alpha.val

    @alpha.setter
    def alpha(self, a: float | None):
        if a is None:
            solid_fill = self.spPr.solidFill
            if solid_fill is None:
                return
            srgb_clr = solid_fill.srgbClr
            if srgb_clr is None:
                return
            srgb_clr._remove_alpha()  # pyright: ignore[reportPrivateUsage]
        else:
            solid_fill = self.spPr.get_or_change_to_solidFill()
            srgb_clr = solid_fill.get_or_add_srgbClr()
            alpha = srgb_clr.get_or_add_alpha()
            alpha.val = a

    def add_p(self) -> CT_P:
        return self._txbx_content.add_p()

    @property
    def _txbx_content(self) -> CT_TxbxContent:
        txbx_content = getattr(self, "__txbx_content", None)
        if txbx_content is None:
            txbx_content = self.txbx.txbxContent
            setattr(self, "__txbx_content", txbx_content)
        return txbx_content

    @property
    def p_lst(self) -> list[CT_P]:
        return self._txbx_content.p_lst

    @p_lst.setter
    def p_lst(self, value: list[CT_P]):
        self._txbx_content.clear_content()
        self._txbx_content.p_lst = value

    def add_tbl(self, rows: int, cols: int, width: Length):
        """Return table of `width` having `rows` rows and `cols` columns.

        The table is appended appended at the end of the content in this container.

        `width` is evenly distributed between the table columns.
        """
        from docx.oxml.table import CT_Tbl

        tbl = CT_Tbl.new_tbl(rows, cols, width)
        self._txbx_content._insert_tbl(tbl)  # pyright: ignore[reportPrivateUsage]
        return tbl

    def clear_content(self):
        self._txbx_content.clear_content()
