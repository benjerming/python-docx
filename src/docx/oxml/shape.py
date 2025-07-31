"""Custom element classes for shape-related elements like `<w:inline>`."""

from __future__ import annotations

from typing import TYPE_CHECKING, Callable, cast

from docx.oxml.ns import nsdecls
from docx.oxml.parser import parse_xml
from docx.oxml.simpletypes import (
    ST_ColorAlpha,
    ST_Coordinate,
    ST_DrawingElementId,
    ST_HexColor,
    ST_PositiveCoordinate,
    ST_RelationshipId,
    ST_SignHexColor,
    XsdInt,
    XsdString,
    XsdToken,
)
from docx.oxml.xmlchemy import (
    BaseOxmlElement,
    Choice,
    OneAndOnlyOne,
    OptionalAttribute,
    RequiredAttribute,
    ZeroOrOne,
    ZeroOrOneChoice,
)
from docx.shared import Pt, RGBColor

if TYPE_CHECKING:
    from docx.oxml.textbox import CT_Wsp
    from docx.shared import Length


class CT_Anchor(BaseOxmlElement):
    """``<wp:anchor>`` element, container for a "floating" shape."""

    # Attributes
    distT: int = RequiredAttribute("distT", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    distB: int = RequiredAttribute("distB", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    distL: int = RequiredAttribute("distL", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    distR: int = RequiredAttribute("distR", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    simplePos: str = RequiredAttribute("simplePos", XsdString)  # pyright: ignore[reportAssignmentType]
    relativeHeight: int = RequiredAttribute("relativeHeight", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    behindDoc: int = RequiredAttribute("behindDoc", XsdInt)  # pyright: ignore[reportAssignmentType]
    locked: str = RequiredAttribute("locked", XsdString)  # pyright: ignore[reportAssignmentType]
    layoutInCell: str = RequiredAttribute("layoutInCell", XsdString)  # pyright: ignore[reportAssignmentType]
    allowOverlap: str = RequiredAttribute("allowOverlap", XsdString)  # pyright: ignore[reportAssignmentType]

    # Child elements
    simPos: CT_SimPos = OneAndOnlyOne("wp:simplePos")  # pyright: ignore[reportAssignmentType]
    positionH: CT_PositionH = OneAndOnlyOne("wp:positionH")  # pyright: ignore[reportAssignmentType]
    positionV: CT_PositionV = OneAndOnlyOne("wp:positionV")  # pyright: ignore[reportAssignmentType]
    extent: CT_Extent = OneAndOnlyOne("wp:extent")  # pyright: ignore[reportAssignmentType]
    effectExtent: CT_EffectExtent = OneAndOnlyOne("wp:effectExtent")  # pyright: ignore[reportAssignmentType]
    wrapChoice = ZeroOrOneChoice(
        (
            Choice("wp:wrapNone"),
            Choice("wp:wrapSquare"),
            Choice("wp:wrapTight"),
            Choice("wp:wrapThrough"),
        )
    )
    docPr: CT_DocPr | None = ZeroOrOne("wp:docPr")  # pyright: ignore[reportAssignmentType]
    cNvGraphicFramePr: CT_CNvGraphicFramePr | None = ZeroOrOne("wp:cNvGraphicFramePr")  # pyright: ignore[reportAssignmentType]
    graphic: CT_GraphicalObject = OneAndOnlyOne("a:graphic")  # pyright: ignore[reportAssignmentType]

    @classmethod
    def new_textbox_anchor(
        cls,
        wsp: CT_Wsp,
        left: Length | None = None,
        top: Length | None = None,
        width: Length | None = None,
        height: Length | None = None,
    ) -> CT_Anchor:
        anchor = cls.new(pos_x=left, pos_y=top, cx=width, cy=height)
        anchor.graphic.graphicData._insert_wsp(wsp)  # pyright: ignore[reportPrivateUsage]
        return anchor

    @classmethod
    def new_pic_anchor(
        cls,
        pic: CT_Picture,
        left: Length,
        top: Length,
        width: Length,
        height: Length,
        behind_doc: bool = False,
    ) -> CT_Anchor:
        anchor = cls.new(pos_x=left, pos_y=top, cx=width, cy=height, behind_doc=behind_doc)
        anchor.graphic.graphicData._insert_pic(pic)  # pyright: ignore[reportPrivateUsage]
        return anchor

    @classmethod
    def new(
        cls,
        pos_x: Length | None = None,
        pos_y: Length | None = None,
        cx: Length | None = None,
        cy: Length | None = None,
        behind_doc: bool = False,
    ) -> CT_Anchor:
        """Create a new anchor element."""
        anchor = cast(CT_Anchor, parse_xml(cls._anchor_xml()))

        # Set attributes
        anchor.distT = 0
        anchor.distB = 0
        anchor.distL = 0
        anchor.distR = 0
        anchor.simplePos = "0"
        anchor.relativeHeight = 0
        anchor.behindDoc = int(behind_doc)
        anchor.locked = "0"
        anchor.layoutInCell = "1"
        anchor.allowOverlap = "1"

        # Set positions
        if pos_x is not None:
            anchor.simPos.x = pos_x
        if pos_y is not None:
            anchor.simPos.y = pos_y
        anchor.positionH.relativeFrom = "page"
        if pos_x is not None:
            anchor.positionH.posOffset.text = str(pos_x)
        anchor.positionV.relativeFrom = "page"
        if pos_y is not None:
            anchor.positionV.posOffset.text = str(pos_y)

        # Set size
        if cx is not None:
            anchor.extent.cx = cx
        if cy is not None:
            anchor.extent.cy = cy

        # Set effect extent
        anchor.effectExtent.l = 0
        anchor.effectExtent.t = 0
        anchor.effectExtent.r = 0
        anchor.effectExtent.b = 0

        return anchor

    @classmethod
    def _anchor_xml(cls):
        return (
            "<wp:anchor %s>\n"
            '  <wp:simplePos x="0" y="0"/>\n'
            '  <wp:positionH relativeFrom="page">\n'
            "    <wp:posOffset>0</wp:posOffset>\n"
            "  </wp:positionH>\n"
            '  <wp:positionV relativeFrom="page">\n'
            "    <wp:posOffset>0</wp:posOffset>\n"
            "  </wp:positionV>\n"
            '  <wp:extent cx="0" cy="0"/>\n'
            '  <wp:effectExtent l="0" t="0" r="0" b="0"/>\n'
            "  <wp:wrapNone/>\n"
            # '  <wp:docPr id="" name=""/>\n'
            # "  <wp:cNvGraphicFramePr/>\n"
            "  <a:graphic>\n"
            '    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/>\n'
            "  </a:graphic>\n"
            "</wp:anchor>" % nsdecls("wp", "a", "wps", "w")
        )


class CT_SimPos(BaseOxmlElement):
    """``<wp:simplePos>`` element, simple position."""

    x: int = RequiredAttribute("x", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    y: int = RequiredAttribute("y", ST_Coordinate)  # pyright: ignore[reportAssignmentType]


class CT_PositionH(BaseOxmlElement):
    """``<wp:positionH>`` element, horizontal position."""

    relativeFrom: str = RequiredAttribute("relativeFrom", XsdString)  # pyright: ignore[reportAssignmentType]
    posOffset: CT_PositionOffset = OneAndOnlyOne("wp:posOffset")  # pyright: ignore[reportAssignmentType]


class CT_PositionV(BaseOxmlElement):
    """``<wp:positionV>`` element, vertical position."""

    relativeFrom: str = RequiredAttribute("relativeFrom", XsdString)  # pyright: ignore[reportAssignmentType]
    posOffset: CT_PositionOffset = OneAndOnlyOne("wp:posOffset")  # pyright: ignore[reportAssignmentType]


class CT_PositionOffset(BaseOxmlElement):
    """``<wp:posOffset>`` element, position offset value."""

    def __str__(self):
        return self.text or ""


class CT_Extent(BaseOxmlElement):
    """``<wp:extent>`` element, extent of drawing object."""

    cx: int = RequiredAttribute("cx", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    cy: int = RequiredAttribute("cy", ST_Coordinate)  # pyright: ignore[reportAssignmentType]


class CT_EffectExtent(BaseOxmlElement):
    """``<wp:effectExtent>`` element, effect extent."""

    l: int = RequiredAttribute("l", ST_Coordinate)  # pyright: ignore[reportAssignmentType]  # noqa: E741
    t: int = RequiredAttribute("t", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    r: int = RequiredAttribute("r", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    b: int = RequiredAttribute("b", ST_Coordinate)  # pyright: ignore[reportAssignmentType]


class CT_WrapNone(BaseOxmlElement):
    """``<wp:wrapNone>`` element, no text wrapping."""


class CT_WrapSquare(BaseOxmlElement):
    """``<wp:wrapSquare>`` element, square text wrapping."""


class CT_WrapTight(BaseOxmlElement):
    """``<wp:wrapTight>`` element, tight text wrapping."""


class CT_WrapThrough(BaseOxmlElement):
    """``<wp:wrapThrough>`` element, through text wrapping."""


class CT_DocPr(BaseOxmlElement):
    """``<wp:docPr>`` element, document properties."""

    id: int = RequiredAttribute("id", ST_DrawingElementId)  # pyright: ignore[reportAssignmentType]
    name: str = RequiredAttribute("name", XsdString)  # pyright: ignore[reportAssignmentType]


class CT_CNvGraphicFramePr(BaseOxmlElement):
    """``<wp:cNvGraphicFramePr>`` element, non-visual graphic frame properties."""


class CT_GeomGuideList(BaseOxmlElement):
    """``<a:avLst>`` element, contains adjustment values for preset geometry."""


class CT_Ln(BaseOxmlElement):
    """``<a:ln>`` element, line properties."""

    w: int | None = OptionalAttribute("w", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    noFill: CT_NoFill = ZeroOrOne("a:noFill")  # pyright: ignore[reportAssignmentType]


class CT_NoAutoFit(BaseOxmlElement):
    """``<a:noAutofit>`` element, specifies no autofit for text."""


class CT_NoFill(BaseOxmlElement):
    """``<a:noFill>`` element, no fill."""


class CT_NormAutoFit(BaseOxmlElement):
    """``<a:normAutofit>`` element, specifies normal autofit for text."""


class CT_SchemeColor(BaseOxmlElement):
    """``<a:schemeClr>`` element, scheme color reference."""

    val: str | None = OptionalAttribute("val", XsdString)  # pyright: ignore[reportAssignmentType]


class CT_Alpha(BaseOxmlElement):
    """``<a:alpha>`` element, alpha value."""

    val: float = RequiredAttribute("val", ST_ColorAlpha)  # pyright: ignore[reportAssignmentType]


class CT_SRGBColor(BaseOxmlElement):
    """``<a:srgbClr>`` element, sRGB color reference."""

    get_or_add_alpha: Callable[[], CT_Alpha]
    _remove_alpha: Callable[[], None]

    val: RGBColor = RequiredAttribute("val", ST_HexColor)  # pyright: ignore[reportAssignmentType]
    alpha: CT_Alpha | None = ZeroOrOne("a:alpha")  # pyright: ignore[reportAssignmentType]


class CT_SolidFill(BaseOxmlElement):
    """``<a:solidFill>`` element, solid color fill."""

    get_or_add_srgbClr: Callable[[], CT_SRGBColor]
    srgbClr: CT_SRGBColor | None = ZeroOrOne("a:srgbClr")  # pyright: ignore[reportAssignmentType]


class CT_SpAutoFit(BaseOxmlElement):
    """``<a:autoFit>`` element, specifies auto fit for text."""


class CT_Blip(BaseOxmlElement):
    """``<a:blip>`` element, specifies image source and adjustments such as alpha and
    tint."""

    embed: str | None = OptionalAttribute(  # pyright: ignore[reportAssignmentType]
        "r:embed", ST_RelationshipId
    )
    link: str | None = OptionalAttribute(  # pyright: ignore[reportAssignmentType]
        "r:link", ST_RelationshipId
    )


class CT_BlipFillProperties(BaseOxmlElement):
    """``<pic:blipFill>`` element, specifies picture properties."""

    blip: CT_Blip = ZeroOrOne(  # pyright: ignore[reportAssignmentType]
        "a:blip", successors=("a:srcRect", "a:tile", "a:stretch")
    )


class CT_GraphicalObject(BaseOxmlElement):
    """``<a:graphic>`` element, container for a DrawingML object."""

    graphicData: CT_GraphicalObjectData = OneAndOnlyOne(  # pyright: ignore[reportAssignmentType]
        "a:graphicData"
    )


class CT_GraphicalObjectData(BaseOxmlElement):
    """``<a:graphicData>`` element, container for the XML of a DrawingML object."""

    _insert_pic: Callable[[CT_Picture], None]
    _insert_wsp: Callable[[CT_Wsp], None]

    wsp: CT_Wsp | None = ZeroOrOne("wps:wsp")  # pyright: ignore[reportAssignmentType]
    pic: CT_Picture | None = ZeroOrOne("pic:pic")  # pyright: ignore[reportAssignmentType]
    uri: str = RequiredAttribute("uri", XsdToken)  # pyright: ignore[reportAssignmentType]


class CT_Inline(BaseOxmlElement):
    """`<wp:inline>` element, container for an inline shape."""

    get_or_add_docPr: Callable[[], CT_NonVisualDrawingProps]

    extent: CT_PositiveSize2D = OneAndOnlyOne("wp:extent")  # pyright: ignore[reportAssignmentType]
    docPr: CT_NonVisualDrawingProps | None = ZeroOrOne(  # pyright: ignore[reportAssignmentType]
        "wp:docPr"
    )
    graphic: CT_GraphicalObject = OneAndOnlyOne(  # pyright: ignore[reportAssignmentType]
        "a:graphic"
    )

    @classmethod
    def new(cls, cx: Length, cy: Length, shape_id: int | None, pic: CT_Picture) -> CT_Inline:
        """Return a new ``<wp:inline>`` element populated with the values passed as
        parameters."""
        inline = cast(CT_Inline, parse_xml(cls._inline_xml()))
        inline.extent.cx = cx
        inline.extent.cy = cy
        if shape_id is not None:
            doc_pr = inline.get_or_add_docPr()
            doc_pr.id = shape_id
            doc_pr.name = "Picture %d" % shape_id
        inline.graphic.graphicData.uri = "http://schemas.openxmlformats.org/drawingml/2006/picture"
        inline.graphic.graphicData._insert_pic(pic)  # pyright: ignore[reportPrivateUsage]
        return inline

    @classmethod
    def new_pic_inline(
        cls, shape_id: int | None, rId: str, filename: str, cx: Length, cy: Length
    ) -> CT_Inline:
        """Create `wp:inline` element containing a `pic:pic` element.

        The contents of the `pic:pic` element is taken from the argument values.
        """
        pic_id = 0  # Word doesn't seem to use this, but does not omit it
        pic = CT_Picture.new(pic_id, filename, rId, cx, cy)
        inline = cls.new(cx, cy, shape_id, pic)
        return inline

    @classmethod
    def _inline_xml(cls):
        return (
            "<wp:inline %s>\n"
            '  <wp:extent cx="914400" cy="914400"/>\n'
            # '  <wp:docPr id="666" name="unnamed"/>\n'
            "  <wp:cNvGraphicFramePr>\n"
            '    <a:graphicFrameLocks noChangeAspect="1"/>\n'
            "  </wp:cNvGraphicFramePr>\n"
            "  <a:graphic>\n"
            '    <a:graphicData uri="URI not set"/>\n'
            "  </a:graphic>\n"
            "</wp:inline>" % nsdecls("wp", "a", "pic", "r")
        )


class CT_NonVisualDrawingProps(BaseOxmlElement):
    """Used for ``<wp:docPr>`` element, and perhaps others.

    Specifies the id and name of a DrawingML drawing.
    """

    id: int = RequiredAttribute("id", ST_DrawingElementId)  # pyright: ignore[reportAssignmentType]
    name: str = RequiredAttribute("name", XsdString)  # pyright: ignore[reportAssignmentType]


class CT_NonVisualPictureProperties(BaseOxmlElement):
    """``<pic:cNvPicPr>`` element, specifies picture locking and resize behaviors."""


class CT_Picture(BaseOxmlElement):
    """``<pic:pic>`` element, a DrawingML picture."""

    nvPicPr: CT_PictureNonVisual = OneAndOnlyOne(  # pyright: ignore[reportAssignmentType]
        "pic:nvPicPr"
    )
    blipFill: CT_BlipFillProperties = OneAndOnlyOne(  # pyright: ignore[reportAssignmentType]
        "pic:blipFill"
    )
    spPr: CT_ShapeProperties = OneAndOnlyOne("pic:spPr")  # pyright: ignore[reportAssignmentType]

    @classmethod
    def new(cls, pic_id: int | None, filename: str, rId: str, cx: Length, cy: Length) -> CT_Picture:
        """A new minimum viable `<pic:pic>` (picture) element."""
        pic = cast(CT_Picture, parse_xml(cls._pic_xml()))
        if pic_id is not None:
            cnv_pr = pic.nvPicPr.get_or_add_cNvPr()
            cnv_pr.id = pic_id
            cnv_pr.name = filename
        pic.blipFill.blip.embed = rId
        pic.spPr.cx = cx
        pic.spPr.cy = cy
        return pic

    @classmethod
    def _pic_xml(cls):
        return (
            "<pic:pic %s>\n"
            "  <pic:nvPicPr>\n"
            # '    <pic:cNvPr id="666" name="unnamed"/>\n'
            "    <pic:cNvPicPr/>\n"
            "  </pic:nvPicPr>\n"
            "  <pic:blipFill>\n"
            "    <a:blip/>\n"
            "    <a:stretch>\n"
            "      <a:fillRect/>\n"
            "    </a:stretch>\n"
            "  </pic:blipFill>\n"
            "  <pic:spPr>\n"
            "    <a:xfrm>\n"
            '      <a:off x="0" y="0"/>\n'
            '      <a:ext cx="914400" cy="914400"/>\n'
            "    </a:xfrm>\n"
            '    <a:prstGeom prst="rect"/>\n'
            "  </pic:spPr>\n"
            "</pic:pic>" % nsdecls("pic", "a", "r")
        )


class CT_PictureNonVisual(BaseOxmlElement):
    """``<pic:nvPicPr>`` element, non-visual picture properties."""

    get_or_add_cNvPr: Callable[[], CT_NonVisualDrawingProps]
    cNvPr: CT_NonVisualDrawingProps | None = ZeroOrOne("pic:cNvPr")  # pyright: ignore[reportAssignmentType]


class CT_Point2D(BaseOxmlElement):
    """Used for ``<a:off>`` element, and perhaps others.

    Specifies an x, y coordinate (point).
    """

    x: int = RequiredAttribute("x", ST_Coordinate)  # pyright: ignore[reportAssignmentType]
    y: int = RequiredAttribute("y", ST_Coordinate)  # pyright: ignore[reportAssignmentType]


class CT_PositiveSize2D(BaseOxmlElement):
    """Used for ``<wp:extent>`` element, and perhaps others later.

    Specifies the size of a DrawingML drawing.
    """

    cx: Length = RequiredAttribute(  # pyright: ignore[reportAssignmentType]
        "cx", ST_PositiveCoordinate
    )
    cy: Length = RequiredAttribute(  # pyright: ignore[reportAssignmentType]
        "cy", ST_PositiveCoordinate
    )


class CT_PresetGeometry2D(BaseOxmlElement):
    """``<a:prstGeom>`` element, specifies an preset autoshape geometry, such as
    ``rect``."""


class CT_RelativeRect(BaseOxmlElement):
    """``<a:fillRect>`` element, specifying picture should fill containing rectangle
    shape."""


class CT_ShapeProperties(BaseOxmlElement):
    """``<pic:spPr>`` element, specifies size and shape of picture container."""

    get_or_add_xfrm: Callable[[], CT_Transform2D]

    xfrm: CT_Transform2D | None = ZeroOrOne(
        "a:xfrm",
        successors=(
            "a:custGeom",
            "a:prstGeom",
            "a:ln",
            "a:effectLst",
            "a:effectDag",
            "a:scene3d",
            "a:sp3d",
            "a:extLst",
        ),
    )  # pyright: ignore[reportAssignmentType]

    @property
    def cx(self) -> Length | None:
        """Shape width as an instance of Emu, or None if not present."""
        xfrm = self.xfrm
        if xfrm is None:
            return None
        return xfrm.cx

    @cx.setter
    def cx(self, value: Length):
        xfrm = self.get_or_add_xfrm()
        xfrm.cx = value

    @property
    def cy(self) -> Length | None:
        """Shape height as an instance of Emu, or None if not present."""
        xfrm = self.xfrm
        if xfrm is None:
            return None
        return xfrm.cy

    @cy.setter
    def cy(self, value: Length):
        xfrm = self.get_or_add_xfrm()
        xfrm.cy = value


class CT_StretchInfoProperties(BaseOxmlElement):
    """``<a:stretch>`` element, specifies how picture should fill its containing
    shape."""


class CT_Transform2D(BaseOxmlElement):
    """``<a:xfrm>`` element, specifies size and shape of picture container."""

    # Type declarations for methods added by metaclass
    get_or_add_ext: Callable[[], CT_PositiveSize2D]
    get_or_add_off: Callable[[], CT_Point2D]

    off: CT_Point2D | None = ZeroOrOne("a:off", successors=("a:ext",))  # pyright: ignore[reportAssignmentType]
    ext: CT_PositiveSize2D | None = ZeroOrOne("a:ext", successors=())  # pyright: ignore[reportAssignmentType]

    @property
    def cx(self) -> Length | None:
        ext = self.ext
        if ext is None:
            return None
        return ext.cx

    @cx.setter
    def cx(self, value: Length):
        ext = self.get_or_add_ext()
        ext.cx = value

    @property
    def cy(self) -> Length | None:
        ext = self.ext
        if ext is None:
            return None
        return ext.cy

    @cy.setter
    def cy(self, value: Length):
        ext = self.get_or_add_ext()
        ext.cy = value


# <w:pict>
#     <v:shape style="position:absolute;\
#                     left:0pt;\
#                     margin-left:50pt;\
#                     margin-top:30pt;\
#                     height:50pt;\
#                     width:300pt;\
#                     z-index:251659264;\
#                     mso-width-relative:page;\
#                     mso-height-relative:page;"
#               filled="f"
#               stroked="t"
#               coordsize="5000,10"
#               path="m0,0l5000,0e">
#         <v:stroke weight="1pt" color="#FF0000" miterlimit="10" joinstyle="miter"/>
#     </v:shape>
# </w:pict>


class CT_Pict(BaseOxmlElement):
    """``<w:pict>`` element, container for a vml shape."""


class CT_VShape(BaseOxmlElement):
    """``<v:shape>`` element, a vml shape."""

    style: str = RequiredAttribute("style", XsdString)  # pyright: ignore[reportAssignmentType]
    filled: str = RequiredAttribute("filled", XsdString)  # pyright: ignore[reportAssignmentType]
    stroked: str = RequiredAttribute("stroked", XsdString)  # pyright: ignore[reportAssignmentType]
    coordsize: str = RequiredAttribute("coordsize", XsdString)  # pyright: ignore[reportAssignmentType]
    path: str = RequiredAttribute("path", XsdString)  # pyright: ignore[reportAssignmentType]
    stroke: CT_VStroke | None = ZeroOrOne("v:stroke")  # pyright: ignore[reportAssignmentType]
    fill: CT_VFill | None = ZeroOrOne("v:fill")  # pyright: ignore[reportAssignmentType]

    get_or_add_stroke: Callable[[], CT_VStroke]
    get_or_add_fill: Callable[[], CT_VFill]

    @classmethod
    def new(cls) -> CT_VShape:
        shape = cast(CT_VShape, parse_xml(cls._vshape_xml()))
        return shape

    @classmethod
    def new_stroke(
        cls,
        start: tuple[Length, Length],
        end: tuple[Length, Length],
        w: Length,
        color: RGBColor,
        opacity: float | None = None,
    ) -> CT_VShape:
        shape = cls.new()
        shape.stroked = "t"
        shape._update_stroke_attrs(start, end, w)
        stroke = shape.get_or_add_stroke()
        stroke.weight = f"{w.pt:.2f}pt"
        stroke.color = color
        if opacity is not None:
            stroke.opacity = f"{opacity:.2f}"
        stroke.miterlimit = 10
        stroke.joinstyle = "miter"
        return shape

    @classmethod
    def new_fill(
        cls,
        rect: tuple[Length, Length, Length, Length],
        color: RGBColor,
        opacity: float | None = None,
    ) -> CT_VShape:
        shape = cls.new()
        shape.filled = "t"
        shape._update_fill_attrs(rect)
        fill = shape.get_or_add_fill()
        fill.color = color
        if opacity is not None:
            fill.opacity = f"{opacity:.2f}"
        return shape

    @classmethod
    def _vshape_xml(cls):
        return (
            """<v:shape %s style="" filled="f" stroked="f" coordsize="" path="">\n"""
            "</v:shape>" % nsdecls("v")
        )

    def _make_style(self, left: Length, top: Length, width: Length, height: Length):
        return (
            f"""position:absolute;"""
            f"""left:0pt;"""
            f"""margin-left:{left.pt:.2f}pt;"""
            f"""margin-top:{top.pt:.2f}pt;"""
            f"""width:{width.pt:.2f}pt;"""
            f"""height:{height.pt:.2f}pt;"""
            """mso-width-relative:page;"""
            """mso-height-relative:page;"""
        )

    def _update_fill_attrs(self, rect: tuple[Length, Length, Length, Length]):
        x0, y0, x1, y1 = rect
        w, h = x1.pt - x0.pt, y1.pt - y0.pt
        self.style = self._make_style(x0, y0, Pt(w), Pt(h))

        # 坐标系放大100倍(保留小数点后2位精度)
        w = int(w * 100)
        h = int(h * 100)

        self.coordsize = f"{w},{h}"
        self.path = f"m0,0l{w},0l{w},{h}l0,{h}l0,0e"

    def _update_stroke_attrs(
        self, start: tuple[Length, Length], end: tuple[Length, Length], linewidth: Length
    ):
        min_x = min(start[0], end[0])
        max_x = max(start[0], end[0])
        min_y = min(start[1], end[1])
        max_y = max(start[1], end[1])

        w = max_x.pt - min_x.pt
        h = max_y.pt - min_y.pt

        # expand linewidth to get the bbox
        if w < h:  # vertical
            w += linewidth.pt
        else:  # horizontal
            h += linewidth.pt

        x0 = start[0].pt - min_x.pt
        y0 = start[1].pt - min_y.pt
        x1 = end[0].pt - min_x.pt
        y1 = end[1].pt - min_y.pt
        self.style = self._make_style(min_x, min_y, Pt(w), Pt(h))

        # 坐标系放大100倍(保留小数点后2位精度)
        w = int(w * 100)
        h = int(h * 100)
        x0 = int(x0 * 100)
        y0 = int(y0 * 100)
        x1 = int(x1 * 100)
        y1 = int(y1 * 100)

        self.coordsize = f"{w},{h}"
        self.path = f"m{x0},{y0}l{x1},{y1}e"


class CT_VFill(BaseOxmlElement):
    """``<v:fill>`` element, a vml fill."""

    color: RGBColor | None = OptionalAttribute("color", ST_SignHexColor)  # pyright: ignore[reportAssignmentType]
    opacity: str | None = OptionalAttribute("opacity", XsdString)  # pyright: ignore[reportAssignmentType]


class CT_VStroke(BaseOxmlElement):
    """``<v:stroke>`` element, a vml stroke."""

    weight: str | None = OptionalAttribute("weight", XsdString)  # pyright: ignore[reportAssignmentType]
    color: RGBColor | None = OptionalAttribute("color", ST_SignHexColor)  # pyright: ignore[reportAssignmentType]
    opacity: str | None = OptionalAttribute("opacity", XsdString)  # pyright: ignore[reportAssignmentType]
    miterlimit: int | None = OptionalAttribute("miterlimit", XsdInt)  # pyright: ignore[reportAssignmentType]
    joinstyle: str | None = OptionalAttribute("joinstyle", XsdString)  # pyright: ignore[reportAssignmentType]
