"""Word (.docx) styling, font normalization, and OOXML helpers."""

from __future__ import annotations

import logging
import math
import re
from typing import Optional
from urllib.parse import quote, urlsplit, urlunsplit

from docx.document import Document as DocxDocument
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from pdf2word.models import Color, ConversionOptions, FontStyle
from pdf2word.utils import clamp, contains_cjk

logger = logging.getLogger(__name__)

# Maximum character length enforced by python-docx for OOXML core properties.
CORE_PROPERTY_MAX_LENGTH: int = 255

# Word's practical hyperlink target URL length ceiling.
_MAX_HYPERLINK_URL_LENGTH: int = 2048

# Allowed external URI schemes for Word hyperlinks.
_ALLOWED_URI_SCHEMES: set[str] = {"http", "https", "mailto", "ftp", "ftps", "tel"}

# Illegal XML 1.0 characters (control chars excluding \t, \n, \r; surrogates; non-chars).
_ILLEGAL_XML_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff\ufffe\uffff]"
)

# Whitespace (including non-breaking spaces) to normalize in single-line properties.
_COLLAPSE_WS_RE = re.compile(r"[\s\u00a0\u200b\ufeff]+")

# PDF embedded subset prefix, e.g., "ABCDEE+SimSun".
_SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")

# Style suffixes appended to PDF PostScript font names.
_FONT_STYLE_SUFFIX_RE = re.compile(
    r"[-,_ ]?(BoldItalic|BoldOblique|BoldMT|ItalicMT|Oblique|"
    r"Bold|Italic|Regular|Normal|Medium|Light|Heavy|Black|Semibold|SemiBold|"
    r"Demibold|DemiBold|Condensed|Narrow|Book|Roman|MT|PSMT|PS|Std|Pro|SC|TC|GB|W\d)$",
    re.IGNORECASE,
)

# Canonical PDF font name -> Word/WPS font family mapping (keys lowercased & compacted).
_CJK_FONT_MAP: dict[str, str] = {
    "simsun": "宋体",
    "nsimsun": "新宋体",
    "songti": "宋体",
    "songtisc": "宋体",
    "songtitc": "宋体",
    "stsong": "宋体",
    "stsonglight": "宋体",
    "fzshusong": "宋体",
    "fzsong": "宋体",
    "mingliu": "细明体",
    "pmingliu": "新细明体",
    "notoserifcjk": "宋体",
    "notoserifsc": "宋体",
    "sourcehanserif": "宋体",
    "simhei": "黑体",
    "heiti": "黑体",
    "heitisc": "黑体",
    "heititc": "黑体",
    "stheiti": "黑体",
    "stxihei": "黑体",
    "fzhei": "黑体",
    "microsoftyahei": "微软雅黑",
    "microsoftyaheiui": "微软雅黑",
    "msyahei": "微软雅黑",
    "yahei": "微软雅黑",
    "pingfang": "苹方",
    "pingfangsc": "苹方",
    "pingfangtc": "苹方",
    "notosanscjk": "微软雅黑",
    "notosanssc": "微软雅黑",
    "sourcehansans": "微软雅黑",
    "dengxian": "等线",
    "kaiti": "楷体",
    "kaitigb2312": "楷体",
    "kaitisc": "楷体",
    "stkaiti": "楷体",
    "fzkai": "楷体",
    "fangsong": "仿宋",
    "fangsonggb2312": "仿宋",
    "stfangsong": "仿宋",
    "fzfangsong": "仿宋",
    "lisu": "隶书",
    "youyuan": "幼圆",
    "stzhongsong": "华文中宋",
    "stxinwei": "华文新魏",
    "stxingkai": "华文行楷",
    "stliti": "华文隶书",
    "stsongti": "宋体",
    "msmincho": "MS Mincho",
    "msgothic": "MS Gothic",
    "yugothic": "Yu Gothic",
    "yumincho": "Yu Mincho",
    "malgungothic": "Malgun Gothic",
}

_LATIN_FONT_MAP: dict[str, str] = {
    "timesnewroman": "Times New Roman",
    "timesnewromanps": "Times New Roman",
    "timesnewromanpsmt": "Times New Roman",
    "times": "Times New Roman",
    "timesroman": "Times New Roman",
    "liberationserif": "Times New Roman",
    "nimbusromno9l": "Times New Roman",
    "nimbusroman": "Times New Roman",
    "helvetica": "Arial",
    "helveticaneue": "Arial",
    "arial": "Arial",
    "arialmt": "Arial",
    "arialunicode": "Arial",
    "arialunicodems": "Arial",
    "liberationsans": "Arial",
    "dejavusans": "Arial",
    "nimbussans": "Arial",
    "calibri": "Calibri",
    "cambria": "Cambria",
    "candara": "Candara",
    "consolas": "Consolas",
    "constantia": "Constantia",
    "corbel": "Corbel",
    "courier": "Courier New",
    "couriernew": "Courier New",
    "couriernewps": "Courier New",
    "couriernewpsmt": "Courier New",
    "liberationmono": "Courier New",
    "dejavusansmono": "Courier New",
    "georgia": "Georgia",
    "verdana": "Verdana",
    "tahoma": "Tahoma",
    "trebuchet": "Trebuchet MS",
    "trebuchetms": "Trebuchet MS",
    "garamond": "Garamond",
    "palatino": "Palatino Linotype",
    "palatinolinotype": "Palatino Linotype",
    "bookantiqua": "Book Antiqua",
    "centurygothic": "Century Gothic",
    "comicsans": "Comic Sans MS",
    "comicsansms": "Comic Sans MS",
    "segoeui": "Segoe UI",
    "symbol": "Symbol",
    "wingdings": "Wingdings",
    "zapfdingbats": "Wingdings",
    "roboto": "Calibri",
    "opensans": "Calibri",
    "lato": "Calibri",
    "inter": "Calibri",
}

_KNOWN_CJK_DISPLAY_NAMES: set[str] = set(_CJK_FONT_MAP.values()) | {
    "Microsoft YaHei",
    "SimSun",
    "NSimSun",
    "SimHei",
    "KaiTi",
    "FangSong",
    "DengXian",
}

# Schema child order inside <w:tblPr> (ECMA-376 Part 1, §17.4.59).
_TBLPR_ORDER: list[str] = [
    qn("w:tblStyle"),
    qn("w:tblpPr"),
    qn("w:tblOverlap"),
    qn("w:bidiVisual"),
    qn("w:tblStyleRowBandSize"),
    qn("w:tblStyleColBandSize"),
    qn("w:tblW"),
    qn("w:jc"),
    qn("w:tblCellSpacing"),
    qn("w:tblInd"),
    qn("w:tblBorders"),
    qn("w:shd"),
    qn("w:tblLayout"),
    qn("w:tblCellMar"),
    qn("w:tblLook"),
    qn("w:tblCaption"),
    qn("w:tblDescription"),
]

# Schema child order inside <w:tcPr> (ECMA-376 Part 1, §17.4.70).
_TCPR_ORDER: list[str] = [
    qn("w:cnfStyle"),
    qn("w:tcW"),
    qn("w:gridSpan"),
    qn("w:hMerge"),
    qn("w:vMerge"),
    qn("w:tcBorders"),
    qn("w:shd"),
    qn("w:noWrap"),
    qn("w:tcMar"),
    qn("w:textDirection"),
    qn("w:tcFitText"),
    qn("w:vAlign"),
    qn("w:hideMark"),
]

# Schema child order inside <w:rPr> (ECMA-376 Part 1, §17.3.2.28).
_RPR_ORDER: list[str] = [
    qn("w:rStyle"),
    qn("w:rFonts"),
    qn("w:b"),
    qn("w:bCs"),
    qn("w:i"),
    qn("w:iCs"),
    qn("w:caps"),
    qn("w:smallCaps"),
    qn("w:strike"),
    qn("w:dstrike"),
    qn("w:outline"),
    qn("w:shadow"),
    qn("w:emboss"),
    qn("w:imprint"),
    qn("w:noProof"),
    qn("w:snapToGrid"),
    qn("w:vanish"),
    qn("w:webHidden"),
    qn("w:color"),
    qn("w:spacing"),
    qn("w:w"),
    qn("w:kern"),
    qn("w:position"),
    qn("w:sz"),
    qn("w:szCs"),
    qn("w:highlight"),
    qn("w:u"),
    qn("w:effect"),
    qn("w:bdr"),
    qn("w:shd"),
    qn("w:fitText"),
    qn("w:vertAlign"),
    qn("w:rtl"),
    qn("w:cs"),
    qn("w:em"),
    qn("w:lang"),
]


def sanitize_xml_text(text: object) -> str:
    """Strip characters that are illegal in XML 1.0 / OOXML."""
    if text is None:
        return ""
    if not isinstance(text, str):
        text = str(text)
    if not text:
        return ""
    return _ILLEGAL_XML_RE.sub("", text)


def sanitize_core_property(
    value: object,
    max_length: int = CORE_PROPERTY_MAX_LENGTH,
) -> str:
    """Sanitize and truncate a string for ``python-docx`` core properties.

    ``python-docx`` enforces a strict 255-character limit on string core
    properties (``title``, ``author``, ``subject``, ``comments``, etc.).
    Academic PDFs frequently store full abstracts in ``subject`` along with
    non-breaking spaces (``\\xa0``), newlines, or control characters.
    """
    cleaned = sanitize_xml_text(value)
    if not cleaned:
        return ""
    cleaned = _COLLAPSE_WS_RE.sub(" ", cleaned).strip()
    if max_length <= 0:
        return ""
    if len(cleaned) <= max_length:
        return cleaned
    if max_length <= 3:
        return cleaned[:max_length]
    truncated = cleaned[: max_length - 3].rstrip()
    return f"{truncated}..."


def _safe_finite_float(value: object, default: float) -> float:
    """Return *value* as a finite float, or *default* if invalid/NaN/Inf."""
    if value is None or isinstance(value, bool):
        return default
    try:
        num = float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default
    return num if math.isfinite(num) else default


def _sanitize_font_family(font_name: object, fallback: str) -> str:
    """Sanitize a font family name for OOXML ``w:rFonts`` attributes."""
    cleaned = _COLLAPSE_WS_RE.sub(" ", sanitize_xml_text(font_name)).strip()
    if not cleaned:
        return fallback
    return cleaned[:64]


def sanitize_hyperlink_url(url: object) -> str:
    """Validate and sanitize an external hyperlink URL for OOXML relationships.

    Returns an empty string when *url* is not a valid external URI (e.g., empty,
    non-string, internal PDF anchor like ``#page=2``, or unsafe scheme).
    """
    if not isinstance(url, str):
        return ""
    cleaned = re.sub(r"[\r\n\t]+", "", sanitize_xml_text(url)).strip()
    if not cleaned:
        return ""

    if cleaned.lower().startswith("www."):
        cleaned = f"https://{cleaned}"

    try:
        parts = urlsplit(cleaned)
    except ValueError:
        return ""

    scheme = parts.scheme.lower()
    if scheme not in _ALLOWED_URI_SCHEMES:
        return ""

    if scheme in ("http", "https", "ftp", "ftps"):
        if not parts.netloc:
            return ""
        safe_path = quote(parts.path, safe="/:@!$&'()*+,;=-._~%")
        safe_query = quote(parts.query, safe="=&/:@!$'()*+,;?-._~%")
        safe_fragment = quote(parts.fragment, safe="/:@!$&'()*+,;=?-._~%")
        normalized = urlunsplit(
            (scheme, parts.netloc.strip(), safe_path, safe_query, safe_fragment)
        )
    else:
        # mailto: / tel:
        if not parts.path.strip():
            return ""
        safe_path = quote(parts.path.strip(), safe="@+-._~%:,;")
        safe_query = quote(parts.query, safe="=&?+-._~%:")
        normalized = urlunsplit((scheme, "", safe_path, safe_query, ""))

    if len(normalized) > _MAX_HYPERLINK_URL_LENGTH:
        return ""
    return normalized


def _compact_key(name: str) -> str:
    """Lowercase alphanumeric key for fuzzy PDF font lookup."""
    return re.sub(r"[^a-z0-9]", "", name.lower())


def strip_font_subset_prefix(font_name: str) -> str:
    """Remove PDF 6-letter subset prefixes such as ``ABCDEE+SimSun``."""
    if not font_name:
        return ""
    return _SUBSET_PREFIX_RE.sub("", font_name.strip())


def normalize_font_name(font_name: str) -> str:
    """Normalize a raw PDF font name to a clean Word/WPS family name.

    Examples:
        - ``ABCDEE+SimSun`` -> ``宋体``
        - ``SongtiSC-Regular`` -> ``宋体``
        - ``SimHei`` / ``Heiti`` -> ``黑体``
        - ``MicrosoftYaHei-Bold`` -> ``微软雅黑``
        - ``KaiTi_GB2312`` -> ``楷体``
        - ``TimesNewRomanPSMT`` -> ``Times New Roman``
        - ``Helvetica-Bold`` -> ``Arial``
    """
    cleaned = strip_font_subset_prefix(font_name)
    if not cleaned:
        return ""

    # Already a native CJK font display name (e.g., "宋体", "微软雅黑").
    if contains_cjk(cleaned):
        # Strip trailing weight suffixes like "-Bold" if attached.
        base_cjk = re.split(r"[-,_]", cleaned, maxsplit=1)[0].strip()
        return base_cjk or cleaned

    # Direct exact lookup before stripping style suffixes.
    direct_key = _compact_key(cleaned)
    if direct_key in _CJK_FONT_MAP:
        return _CJK_FONT_MAP[direct_key]
    if direct_key in _LATIN_FONT_MAP:
        return _LATIN_FONT_MAP[direct_key]

    # Iteratively strip style suffixes (e.g., "-BoldItalic", "PSMT", "-Regular").
    stripped = cleaned
    for _ in range(4):
        candidate = _FONT_STYLE_SUFFIX_RE.sub("", stripped).strip(" -_,")
        if not candidate or candidate == stripped:
            break
        stripped = candidate
        key = _compact_key(stripped)
        if key in _CJK_FONT_MAP:
            return _CJK_FONT_MAP[key]
        if key in _LATIN_FONT_MAP:
            return _LATIN_FONT_MAP[key]

    # Prefix/substring fallback for common CJK/Latin families (e.g., FZShuSong-Z01S).
    key = _compact_key(stripped)
    for prefix, mapped in (
        ("microsoftyahei", "微软雅黑"),
        ("yahei", "微软雅黑"),
        ("simsun", "宋体"),
        ("songti", "宋体"),
        ("stsong", "宋体"),
        ("fzshusong", "宋体"),
        ("simhei", "黑体"),
        ("heiti", "黑体"),
        ("kaiti", "楷体"),
        ("fangsong", "仿宋"),
        ("pingfang", "苹方"),
        ("dengxian", "等线"),
        ("sourcehansans", "微软雅黑"),
        ("notosanscjk", "微软雅黑"),
        ("sourcehanserif", "宋体"),
        ("notoserifcjk", "宋体"),
        ("timesnewroman", "Times New Roman"),
        ("helvetica", "Arial"),
        ("arial", "Arial"),
        ("courier", "Courier New"),
        ("calibri", "Calibri"),
        ("cambria", "Cambria"),
    ):
        if key.startswith(prefix):
            return mapped

    # Ignore synthetic/opaque PDF internal font IDs like "CIDFont+F1" or "F12".
    if re.match(r"^(cidfont|font|f\d+|t\d+|tt\d+|g\d+)", key):
        return ""

    return stripped


def is_cjk_font_name(font_name: str) -> bool:
    """Return True if *font_name* refers to an East Asian / CJK font family."""
    if not font_name:
        return False
    if contains_cjk(font_name):
        return True
    if font_name in _KNOWN_CJK_DISPLAY_NAMES:
        return True
    return _compact_key(font_name) in _CJK_FONT_MAP


def resolve_fonts(
    pdf_font_name: str,
    text: str,
    options: ConversionOptions,
) -> tuple[str, str]:
    """Resolve ``(latin_font, cjk_font)`` for a span given PDF font and defaults."""
    default_latin = options.default_latin_font or "Calibri"
    default_cjk = options.default_cjk_font or "Microsoft YaHei"

    normalized = normalize_font_name(pdf_font_name)
    if not normalized:
        return default_latin, default_cjk

    if is_cjk_font_name(normalized):
        return default_latin, normalized

    return normalized, default_cjk


def _insert_ordered_child(
    parent: OxmlElement,
    new_child: OxmlElement,
    tag_order: list[str],
) -> None:
    """Replace any existing child with ``new_child.tag`` at its schema position."""
    for existing in list(parent.findall(new_child.tag)):
        parent.remove(existing)

    try:
        target_rank = tag_order.index(new_child.tag)
    except ValueError:
        parent.append(new_child)
        return

    for idx, child in enumerate(list(parent)):
        try:
            child_rank = tag_order.index(child.tag)
        except ValueError:
            continue
        if child_rank > target_rank:
            parent.insert(idx, new_child)
            return

    parent.append(new_child)


def _apply_rfonts_to_rpr(rpr: OxmlElement, latin_font: str, cjk_font: str) -> None:
    """Set ``<w:rFonts>`` attributes on an ``<w:rPr>`` element."""
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        _insert_ordered_child(rpr, rfonts, _RPR_ORDER)

    # Clear theme-font overrides so explicit font names always win in Word/WPS.
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        attr_q = qn(theme_attr)
        if attr_q in rfonts.attrib:
            del rfonts.attrib[attr_q]

    rfonts.set(qn("w:ascii"), latin_font)
    rfonts.set(qn("w:hAnsi"), latin_font)
    rfonts.set(qn("w:eastAsia"), cjk_font)
    rfonts.set(qn("w:cs"), latin_font)


def set_run_fonts(run, latin_font: str, cjk_font: str) -> None:
    """Set explicit Latin and East Asian fonts on a ``python-docx`` Run."""
    latin = _sanitize_font_family(latin_font, "Calibri")
    cjk = _sanitize_font_family(cjk_font, "Microsoft YaHei")
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    _apply_rfonts_to_rpr(rpr, latin, cjk)


def _set_style_fonts(style, latin_font: str, cjk_font: str) -> None:
    """Set explicit Latin and East Asian fonts on a ``python-docx`` Style."""
    latin = _sanitize_font_family(latin_font, "Calibri")
    cjk = _sanitize_font_family(cjk_font, "Microsoft YaHei")
    style.font.name = latin
    rpr = style._element.get_or_add_rPr()
    _apply_rfonts_to_rpr(rpr, latin, cjk)


def configure_document_styles(doc: DocxDocument, options: ConversionOptions) -> None:
    """Configure base Normal and Heading 1..6 styles with CJK/Latin defaults."""
    latin_font = options.default_latin_font or "Calibri"
    cjk_font = options.default_cjk_font or "Microsoft YaHei"

    if "Normal" in doc.styles:
        normal = doc.styles["Normal"]
        _set_style_fonts(normal, latin_font, cjk_font)
        normal.font.size = Pt(11.0)
        normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        normal.paragraph_format.space_before = Pt(0)
        normal.paragraph_format.space_after = Pt(4)
        normal.paragraph_format.line_spacing = 1.15

    # Heading levels 1..6: (font_size_pt, bold, italic, space_before_pt, space_after_pt, rgb)
    heading_specs: dict[int, tuple[float, bool, bool, float, float, tuple[int, int, int]]] = {
        1: (20.0, True, False, 14.0, 6.0, (0x1B, 0x36, 0x5D)),
        2: (16.0, True, False, 12.0, 4.0, (0x2F, 0x54, 0x96)),
        3: (13.5, True, False, 10.0, 3.0, (0x2F, 0x54, 0x96)),
        4: (12.0, True, False, 8.0, 2.0, (0x33, 0x33, 0x33)),
        5: (11.0, True, False, 6.0, 2.0, (0x44, 0x44, 0x44)),
        6: (10.5, True, True, 4.0, 2.0, (0x55, 0x55, 0x55)),
    }

    for level, (size_pt, is_bold, is_italic, sb, sa, rgb) in heading_specs.items():
        style_name = f"Heading {level}"
        if style_name not in doc.styles:
            continue
        style = doc.styles[style_name]
        _set_style_fonts(style, latin_font, cjk_font)
        style.font.size = Pt(size_pt)
        style.font.bold = is_bold
        style.font.italic = is_italic
        style.font.color.rgb = RGBColor(*rgb)
        style.paragraph_format.space_before = Pt(sb)
        style.paragraph_format.space_after = Pt(sa)
        style.paragraph_format.keep_with_next = True


def set_cell_shading(cell, color: Color) -> None:
    """Apply solid background fill color to a table cell via ``<w:shd>``."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color.to_hex())
    _insert_ordered_child(tc_pr, shd, _TCPR_ORDER)


def set_cell_borders(
    cell,
    top: bool = True,
    bottom: bool = True,
    left: bool = True,
    right: bool = True,
    color_hex: str = "BFBFBF",
    sz: int = 4,
) -> None:
    """Configure individual borders on a table cell via ``<w:tcBorders>``."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    clean_hex = color_hex.lstrip("#").upper() or "BFBFBF"
    sz_str = str(max(1, int(sz)))

    for edge, enabled in (
        ("top", top),
        ("left", left),
        ("bottom", bottom),
        ("right", right),
    ):
        border_el = OxmlElement(f"w:{edge}")
        if enabled:
            border_el.set(qn("w:val"), "single")
            border_el.set(qn("w:sz"), sz_str)
            border_el.set(qn("w:space"), "0")
            border_el.set(qn("w:color"), clean_hex)
        else:
            border_el.set(qn("w:val"), "none")
            border_el.set(qn("w:sz"), "0")
            border_el.set(qn("w:space"), "0")
            border_el.set(qn("w:color"), "auto")
        tc_borders.append(border_el)

    _insert_ordered_child(tc_pr, tc_borders, _TCPR_ORDER)


def set_cell_vertical_align(cell, align: str = "center") -> None:
    """Set vertical alignment (``top``, ``center``, ``bottom``) on a table cell."""
    mapping = {
        "top": "top",
        "center": "center",
        "middle": "center",
        "bottom": "bottom",
    }
    val = mapping.get((align or "center").strip().lower(), "center")
    tc_pr = cell._tc.get_or_add_tcPr()
    v_align = OxmlElement("w:vAlign")
    v_align.set(qn("w:val"), val)
    _insert_ordered_child(tc_pr, v_align, _TCPR_ORDER)


def set_cell_margins(
    cell,
    top_dxa: int = 60,
    bottom_dxa: int = 60,
    left_dxa: int = 100,
    right_dxa: int = 100,
) -> None:
    """Set inner cell padding in twips (1 pt = 20 dxa) via ``<w:tcMar>``."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for edge, val in (
        ("top", top_dxa),
        ("left", left_dxa),
        ("bottom", bottom_dxa),
        ("right", right_dxa),
    ):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), str(max(0, int(val))))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    _insert_ordered_child(tc_pr, tc_mar, _TCPR_ORDER)


def set_cell_width_dxa(cell, width_dxa: int) -> None:
    """Set explicit ``<w:tcW>`` on a table cell in dxa (twips)."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(max(20, int(width_dxa))))
    tc_w.set(qn("w:type"), "dxa")
    _insert_ordered_child(tc_pr, tc_w, _TCPR_ORDER)


def configure_fixed_table_layout(table, col_widths_pt: list[float]) -> None:
    """Configure fixed table width and ``<w:tblGrid>`` so Word respects column widths."""
    total_dxa = max(20, sum(max(20, int(round(w * 20.0))) for w in col_widths_pt))
    tbl = table._tbl
    tbl_pr = tbl.tblPr

    # <w:tblW>
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    _insert_ordered_child(tbl_pr, tbl_w, _TBLPR_ORDER)

    # <w:tblLayout w:type="fixed"/>
    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    _insert_ordered_child(tbl_pr, tbl_layout, _TBLPR_ORDER)

    # Rebuild <w:tblGrid> to match exact column widths.
    tbl_grid = tbl.tblGrid
    if tbl_grid is not None:
        for child in list(tbl_grid):
            tbl_grid.remove(child)
        for w_pt in col_widths_pt:
            grid_col = OxmlElement("w:gridCol")
            grid_col.set(qn("w:w"), str(max(20, int(round(w_pt * 20.0)))))
            tbl_grid.append(grid_col)


def _add_fallback_styled_run(
    paragraph,
    safe_text: str,
    style: FontStyle,
    options: ConversionOptions,
) -> None:
    """Render *safe_text* as a regular styled run when a hyperlink URL is unusable."""
    run = paragraph.add_run(safe_text)
    latin_font, cjk_font = resolve_fonts(style.name, safe_text, options)
    set_run_fonts(run, latin_font, cjk_font)
    if style.bold:
        run.bold = True
    if style.italic:
        run.italic = True
    if style.underline:
        run.underline = True
    if style.strikethrough:
        run.font.strike = True
    if style.superscript:
        run.font.superscript = True
    elif style.subscript:
        run.font.subscript = True
    size_pt = _safe_finite_float(style.size, 0.0)
    if size_pt > 0:
        run.font.size = Pt(clamp(size_pt, 1.0, 144.0))
    if style.color is not None:
        r = int(clamp(_safe_finite_float(style.color.r, 0.0), 0.0, 255.0))
        g = int(clamp(_safe_finite_float(style.color.g, 0.0), 0.0, 255.0))
        b = int(clamp(_safe_finite_float(style.color.b, 0.0), 0.0, 255.0))
        run.font.color.rgb = RGBColor(r, g, b)


def add_hyperlink(
    paragraph,
    text: str,
    url: str,
    style: FontStyle,
    options: ConversionOptions,
) -> Optional[OxmlElement]:
    """Insert a real clickable OOXML ``<w:hyperlink>`` into *paragraph*."""
    safe_text = sanitize_xml_text(text)
    if not safe_text:
        return None

    style = style or FontStyle()
    safe_url = sanitize_hyperlink_url(url)
    if not safe_url:
        _add_fallback_styled_run(paragraph, safe_text, style, options)
        return None

    try:
        part = paragraph.part
        r_id = part.relate_to(safe_url, RT.HYPERLINK, is_external=True)
    except Exception as exc:
        logger.warning("Skipping invalid hyperlink target %r: %s", safe_url, exc)
        _add_fallback_styled_run(paragraph, safe_text, style, options)
        return None

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    hyperlink.set(qn("w:history"), "1")

    run_el = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")

    latin_font, cjk_font = resolve_fonts(style.name, safe_text, options)
    _apply_rfonts_to_rpr(
        rpr,
        _sanitize_font_family(latin_font, "Calibri"),
        _sanitize_font_family(cjk_font, "Microsoft YaHei"),
    )

    if style.bold:
        rpr.append(OxmlElement("w:b"))
    if style.italic:
        rpr.append(OxmlElement("w:i"))
    if style.strikethrough:
        rpr.append(OxmlElement("w:strike"))

    # Use explicit span color if non-black, otherwise standard hyperlink blue.
    if style.color and (style.color.r, style.color.g, style.color.b) != (0, 0, 0):
        color_hex = style.color.to_hex()
    else:
        color_hex = "0563C1"
    color_el = OxmlElement("w:color")
    color_el.set(qn("w:val"), color_hex)
    rpr.append(color_el)

    size_pt = _safe_finite_float(style.size, 0.0)
    if size_pt > 0:
        half_pts = str(int(round(clamp(size_pt, 1.0, 144.0) * 2.0)))
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), half_pts)
        rpr.append(sz)
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), half_pts)
        rpr.append(sz_cs)

    u_el = OxmlElement("w:u")
    u_el.set(qn("w:val"), "single")
    rpr.append(u_el)

    if style.superscript:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rpr.append(va)
    elif style.subscript:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "subscript")
        rpr.append(va)

    run_el.append(rpr)

    t_el = OxmlElement("w:t")
    if safe_text[0].isspace() or safe_text[-1].isspace():
        t_el.set(qn("xml:space"), "preserve")
    t_el.text = safe_text
    run_el.append(t_el)

    hyperlink.append(run_el)
    paragraph._p.append(hyperlink)
    return hyperlink


def add_page_number_field(paragraph) -> None:
    """Append a dynamic Word ``PAGE`` field to *paragraph*."""
    run = paragraph.add_run()
    r_el = run._element

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "

    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")

    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    r_el.append(fld_begin)
    r_el.append(instr)
    r_el.append(fld_sep)
    r_el.append(fld_end)
