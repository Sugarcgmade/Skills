# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "lxml>=5.0",
#   "python-pptx>=0.6.23",
# ]
# ///
"""Reusable PowerPoint + WPS dual-compatible OOXML/OMML helper library.

Import this module from python-pptx slide generation scripts to construct
native editable OMML equations with:
- Shape-level <mc:AlternateContent><mc:Choice Requires="a14"> + <mc:Fallback>
- Explicit Cambria Math binding & upright/italic style control
- Mandatory <m:degHide> on radicals (<m:rad>)
- Context-aware <m:grow> & <m:limLoc> on large n-ary operators (<m:nary>)
- Clean mixed CJK / Latin / inline-OMML paragraph runs
"""

from __future__ import annotations

import copy
import re
from typing import Iterable, List, Optional, Sequence, Tuple, Union

from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

NSMAP_M = {"m": M_NS, "a": A_NS}
NSMAP_MC = {"mc": MC_NS}
NSMAP_A14 = {"a14": A14_NS}

NodeOrNodes = Union[etree._Element, Sequence[etree._Element]]

_CJK_CHUNK_RE = re.compile(
    r"([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef\u2014\u2018\u2019\u201c\u201d\u2026]+)"
)


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _m(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def _p(tag: str) -> str:
    return f"{{{P_NS}}}{tag}"


def _mc(tag: str) -> str:
    return f"{{{MC_NS}}}{tag}"


def _a14(tag: str) -> str:
    return f"{{{A14_NS}}}{tag}"


def _as_list(nodes: Optional[NodeOrNodes]) -> List[etree._Element]:
    if nodes is None:
        return []
    if isinstance(nodes, etree._Element):
        return [nodes]
    return list(nodes)


def _append_all(parent: etree._Element, nodes: Optional[NodeOrNodes]) -> None:
    for node in _as_list(nodes):
        parent.append(node)


def _build_rpr(
    size_pt: float,
    bold: bool = False,
    color: str = "000000",
    latin_font: str = "Cambria Math",
    ea_font: str = "楷体",
    lang: str = "en-US",
) -> etree._Element:
    rpr = etree.Element(
        _a("rPr"),
        lang=lang,
        sz=str(int(round(size_pt * 100))),
        b="1" if bold else "0",
        dirty="0",
    )
    solid = etree.SubElement(rpr, _a("solidFill"))
    etree.SubElement(solid, _a("srgbClr"), val=color.lstrip("#").upper())
    etree.SubElement(rpr, _a("latin"), typeface=latin_font)
    etree.SubElement(rpr, _a("ea"), typeface=ea_font)
    etree.SubElement(rpr, _a("cs"), typeface=latin_font)
    return rpr


def m_run(
    text: str,
    size_pt: float = 16.0,
    italic: bool = True,
    bold: bool = False,
    color: str = "000000",
    math_font: str = "Cambria Math",
    ea_font: str = "楷体",
) -> etree._Element:
    """Create an OMML <m:r> run with explicit Cambria Math font and style."""
    r = etree.Element(_m("r"))
    mrpr = etree.SubElement(r, _m("rPr"))
    if bold and italic:
        etree.SubElement(mrpr, _m("sty"), {_m("val"): "bi"})
    elif bold and not italic:
        etree.SubElement(mrpr, _m("sty"), {_m("val"): "b"})
    elif not italic:
        etree.SubElement(mrpr, _m("sty"), {_m("val"): "p"})
    # Default OMML math run is italic when <m:sty> is omitted.

    r.append(
        _build_rpr(
            size_pt=size_pt,
            bold=bold,
            color=color,
            latin_font=math_font,
            ea_font=ea_font,
            lang="en-US",
        )
    )
    t = etree.SubElement(r, _m("t"))
    if text != text.strip():
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    return r


def m_frac(
    num: NodeOrNodes,
    den: NodeOrNodes,
    frac_type: str = "bar",
) -> etree._Element:
    """Build an OMML fraction <m:f> (frac_type: 'bar', 'lin', 'skw', 'noBar')."""
    f = etree.Element(_m("f"))
    fpr = etree.SubElement(f, _m("fPr"))
    if frac_type != "bar":
        etree.SubElement(fpr, _m("type"), {_m("val"): frac_type})
    num_el = etree.SubElement(f, _m("num"))
    _append_all(num_el, num)
    den_el = etree.SubElement(f, _m("den"))
    _append_all(den_el, den)
    return f


def m_sup(base: NodeOrNodes, sup: NodeOrNodes) -> etree._Element:
    """Build an OMML superscript <m:sSup>."""
    el = etree.Element(_m("sSup"))
    e = etree.SubElement(el, _m("e"))
    _append_all(e, base)
    s = etree.SubElement(el, _m("sup"))
    _append_all(s, sup)
    return el


def m_sub(base: NodeOrNodes, sub: NodeOrNodes) -> etree._Element:
    """Build an OMML subscript <m:sSub>."""
    el = etree.Element(_m("sSub"))
    e = etree.SubElement(el, _m("e"))
    _append_all(e, base)
    s = etree.SubElement(el, _m("sub"))
    _append_all(s, sub)
    return el


def m_subsup(
    base: NodeOrNodes,
    sub: NodeOrNodes,
    sup: NodeOrNodes,
) -> etree._Element:
    """Build an OMML combined subscript + superscript <m:sSubSup>."""
    el = etree.Element(_m("sSubSup"))
    e = etree.SubElement(el, _m("e"))
    _append_all(e, base)
    sub_el = etree.SubElement(el, _m("sub"))
    _append_all(sub_el, sub)
    sup_el = etree.SubElement(el, _m("sup"))
    _append_all(sup_el, sup)
    return el


def m_rad(
    expr: NodeOrNodes,
    deg: Optional[NodeOrNodes] = None,
) -> etree._Element:
    """Build an OMML radical <m:rad> with mandatory <m:degHide> for WPS/PPT."""
    rad = etree.Element(_m("rad"))
    rpr = etree.SubElement(rad, _m("radPr"))
    deg_nodes = _as_list(deg)
    etree.SubElement(rpr, _m("degHide"), {_m("val"): "0" if deg_nodes else "1"})
    deg_el = etree.SubElement(rad, _m("deg"))
    _append_all(deg_el, deg_nodes)
    e = etree.SubElement(rad, _m("e"))
    _append_all(e, expr)
    return rad


def m_nary(
    op: str,
    expr: NodeOrNodes,
    sub: Optional[NodeOrNodes] = None,
    sup: Optional[NodeOrNodes] = None,
    in_matrix_or_table: bool = False,
    grow: Optional[bool] = None,
    lim_loc: Optional[str] = None,
) -> etree._Element:
    """Build an OMML n-ary operator (<m:nary>, e.g., ∑, ∫, ∏).

    - Standalone display default: limLoc='undOvr', grow='1'.
    - Matrix or table-cell default (in_matrix_or_table=True):
      limLoc='subSup', grow='0' to prevent WPS cell blow-up.
    """
    nary = etree.Element(_m("nary"))
    npr = etree.SubElement(nary, _m("naryPr"))
    etree.SubElement(npr, _m("chr"), {_m("val"): op})

    resolved_lim = lim_loc or ("subSup" if in_matrix_or_table else "undOvr")
    resolved_grow = (not in_matrix_or_table) if grow is None else grow

    etree.SubElement(npr, _m("limLoc"), {_m("val"): resolved_lim})
    etree.SubElement(npr, _m("grow"), {_m("val"): "1" if resolved_grow else "0"})

    sub_nodes = _as_list(sub)
    sup_nodes = _as_list(sup)
    if not sub_nodes:
        etree.SubElement(npr, _m("subHide"), {_m("val"): "1"})
    if not sup_nodes:
        etree.SubElement(npr, _m("supHide"), {_m("val"): "1"})

    sub_el = etree.SubElement(nary, _m("sub"))
    _append_all(sub_el, sub_nodes)
    sup_el = etree.SubElement(nary, _m("sup"))
    _append_all(sup_el, sup_nodes)
    e = etree.SubElement(nary, _m("e"))
    _append_all(e, expr)
    return nary


def m_delim(
    inner: Union[NodeOrNodes, Sequence[NodeOrNodes]],
    beg: str = "(",
    end: str = ")",
    sep: Optional[str] = None,
    multi_e: bool = False,
) -> etree._Element:
    """Build an OMML adaptive delimiter <m:d> (parentheses, brackets, ⟨⟩, ||)."""
    d = etree.Element(_m("d"))
    dpr = etree.SubElement(d, _m("dPr"))
    etree.SubElement(dpr, _m("begChr"), {_m("val"): beg})
    if sep is not None:
        etree.SubElement(dpr, _m("sepChr"), {_m("val"): sep})
    etree.SubElement(dpr, _m("endChr"), {_m("val"): end})

    if multi_e:
        for group in inner:  # type: ignore[union-attr]
            e = etree.SubElement(d, _m("e"))
            _append_all(e, group)
    else:
        e = etree.SubElement(d, _m("e"))
        _append_all(e, inner)  # type: ignore[arg-type]
    return d


def _enforce_compact_nary(root: etree._Element) -> None:
    """Force grow=0 and limLoc=subSup on any <m:nary> nested inside a matrix/table."""
    for npr in root.findall(f".//{_m('naryPr')}"):
        lim = npr.find(_m("limLoc"))
        if lim is None:
            lim = etree.SubElement(npr, _m("limLoc"))
        lim.set(_m("val"), "subSup")
        gr = npr.find(_m("grow"))
        if gr is None:
            gr = etree.SubElement(npr, _m("grow"))
        gr.set(_m("val"), "0")


def m_matrix(
    rows: Sequence[Sequence[NodeOrNodes]],
    beg: Optional[str] = "[",
    end: Optional[str] = "]",
) -> etree._Element:
    """Build an OMML matrix <m:m>, optionally wrapped in adaptive brackets.

    Automatically enforces grow=0 and limLoc=subSup on nested n-ary operators.
    """
    mat = etree.Element(_m("m"))
    mpr = etree.SubElement(mat, _m("mPr"))
    if rows:
        ncols = max(len(r) for r in rows)
        mcs = etree.SubElement(mpr, _m("mcs"))
        mc = etree.SubElement(mcs, _m("mc"))
        mcpr = etree.SubElement(mc, _m("mcPr"))
        etree.SubElement(mcpr, _m("count"), {_m("val"): str(ncols)})
        etree.SubElement(mcpr, _m("mcJc"), {_m("val"): "center"})

    for row in rows:
        mr = etree.SubElement(mat, _m("mr"))
        for cell in row:
            e = etree.SubElement(mr, _m("e"))
            _append_all(e, cell)

    _enforce_compact_nary(mat)
    if beg is not None or end is not None:
        return m_delim([mat], beg=beg or "", end=end or "")
    return mat


def m_accent(
    base: NodeOrNodes,
    chr_val: str = "\u0304",
) -> etree._Element:
    """Build an OMML accent <m:acc> (e.g., overline \\u0304, hat \\u0302, tilde \\u0303)."""
    acc = etree.Element(_m("acc"))
    apr = etree.SubElement(acc, _m("accPr"))
    etree.SubElement(apr, _m("chr"), {_m("val"): chr_val})
    e = etree.SubElement(acc, _m("e"))
    _append_all(e, base)
    return acc


def m_func(
    name: str,
    arg: NodeOrNodes,
    size_pt: float = 16.0,
    color: str = "000000",
) -> etree._Element:
    """Build an OMML named function <m:func> (e.g., sin, cos, lim, det)."""
    fn = etree.Element(_m("func"))
    fname = etree.SubElement(fn, _m("fName"))
    fname.append(m_run(name, size_pt=size_pt, italic=False, color=color))
    e = etree.SubElement(fn, _m("e"))
    _append_all(e, arg)
    return fn


def m_eqarr(rows: Sequence[NodeOrNodes]) -> etree._Element:
    """Build a vertically aligned multi-line equation array <m:eqArr>."""
    arr = etree.Element(_m("eqArr"))
    for row in rows:
        e = etree.SubElement(arr, _m("e"))
        _append_all(e, row)
    return arr


def _is_inside_table_cell(element: etree._Element) -> bool:
    cur = element
    while cur is not None:
        if cur.tag == _a("tc"):
            return True
        cur = cur.getparent()
    return False


def append_omml_to_paragraph(
    paragraph,
    omml_nodes: NodeOrNodes,
    display: bool = False,
) -> etree._Element:
    """Append an <a14:m><m:oMathPara><m:oMath> block to a python-pptx paragraph."""
    p_el = paragraph._p
    if display:
        ppr = p_el.find(_a("pPr"))
        if ppr is None:
            ppr = etree.Element(_a("pPr"))
            p_el.insert(0, ppr)
        ppr.set("algn", "ctr")

    a14_m = etree.Element(_a14("m"), nsmap={"a14": A14_NS})
    omath_para = etree.SubElement(a14_m, _m("oMathPara"), nsmap={"m": M_NS})
    omath = etree.SubElement(omath_para, _m("oMath"))
    _append_all(omath, omml_nodes)

    if _is_inside_table_cell(p_el):
        _enforce_compact_nary(omath)

    end_para = p_el.find(_a("endParaRPr"))
    if end_para is not None:
        p_el.insert(list(p_el).index(end_para), a14_m)
    else:
        p_el.append(a14_m)
    return a14_m


def _append_plain_run(
    p_el: etree._Element,
    text: str,
    size_pt: float,
    bold: bool,
    color: str,
    latin_font: str,
    ea_font: str,
    lang: str,
) -> etree._Element:
    r = etree.Element(_a("r"))
    r.append(
        _build_rpr(
            size_pt=size_pt,
            bold=bold,
            color=color,
            latin_font=latin_font,
            ea_font=ea_font,
            lang=lang,
        )
    )
    t = etree.SubElement(r, _a("t"))
    if text != text.strip():
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text

    end_para = p_el.find(_a("endParaRPr"))
    if end_para is not None:
        p_el.insert(list(p_el).index(end_para), r)
    else:
        p_el.append(r)
    return r


def append_mixed_runs(
    paragraph,
    segments: Iterable[Tuple[str, Union[str, NodeOrNodes]]],
    size_pt: float = 16.0,
    bold: bool = False,
    color: str = "000000",
    ea_font: str = "楷体",
    latin_font: str = "Times New Roman",
    line_spacing_pct: Optional[int] = None,
    space_after_pt: Optional[float] = None,
) -> None:
    """Append mixed CJK text, Latin/digit text, and inline OMML nodes cleanly.

    Each item in `segments` is either:
      ("text", "中文和 ABC 123")
      ("omml", [om.m_sub(...), ...])
    """
    p_el = paragraph._p
    if line_spacing_pct is not None or space_after_pt is not None:
        ppr = p_el.find(_a("pPr"))
        if ppr is None:
            ppr = etree.Element(_a("pPr"))
            p_el.insert(0, ppr)
        if line_spacing_pct is not None:
            ln_spc = ppr.find(_a("lnSpc"))
            if ln_spc is None:
                ln_spc = etree.SubElement(ppr, _a("lnSpc"))
            ln_spc.clear()
            etree.SubElement(ln_spc, _a("spcPct"), val=str(int(line_spacing_pct * 1000)))
        if space_after_pt is not None:
            spc_aft = ppr.find(_a("spcAft"))
            if spc_aft is None:
                spc_aft = etree.SubElement(ppr, _a("spcAft"))
            spc_aft.clear()
            etree.SubElement(spc_aft, _a("spcPts"), val=str(int(round(space_after_pt * 100))))

    for kind, payload in segments:
        if kind == "omml":
            append_omml_to_paragraph(paragraph, payload, display=False)  # type: ignore[arg-type]
        elif kind == "text":
            text = str(payload)
            if not text:
                continue
            for chunk in _CJK_CHUNK_RE.split(text):
                if not chunk:
                    continue
                is_cjk = bool(_CJK_CHUNK_RE.fullmatch(chunk))
                _append_plain_run(
                    p_el=p_el,
                    text=chunk,
                    size_pt=size_pt,
                    bold=bold,
                    color=color,
                    latin_font=latin_font,
                    ea_font=ea_font,
                    lang="zh-CN" if is_cjk else "en-US",
                )
        else:
            raise ValueError(f"Unsupported segment kind: {kind!r} (expected 'text' or 'omml')")


def _extract_omml_plain_text(a14_m: etree._Element) -> str:
    parts = [t.text for t in a14_m.findall(f".//{_m('t')}") if t.text]
    return "".join(parts) or "[formula]"


def wrap_shape_with_fallback(
    slide,
    shape,
    fallback_text: Optional[str] = None,
    fallback_size_pt: float = 15.0,
    fallback_ea_font: str = "楷体",
) -> etree._Element:
    """Wrap a shape containing OMML in shape-level <mc:AlternateContent>.

    Must be called AFTER all text and OMML content has been added to `shape`.
    Ensures dual compatibility and double-click editability in Microsoft
    PowerPoint and WPS Presentation.
    """
    sp = shape._element
    parent = sp.getparent()
    if parent is None:
        raise ValueError("Shape element has no parent in slide XML tree.")
    if parent.tag == _mc("Choice"):
        return parent.getparent()

    idx = list(parent).index(sp)
    sp_choice = copy.deepcopy(sp)
    sp_fallback = copy.deepcopy(sp)

    # Convert every <a14:m> in the fallback copy into plain-text <a:r>
    a14_nodes = sp_fallback.findall(f".//{_a14('m')}")
    if fallback_text is not None and a14_nodes:
        # Replace first math node with custom fallback text and remove the rest
        first = a14_nodes[0]
        p_parent = first.getparent()
        if p_parent is not None:
            r = etree.Element(_a("r"))
            r.append(
                _build_rpr(
                    size_pt=fallback_size_pt,
                    bold=False,
                    color="000000",
                    latin_font="Cambria Math",
                    ea_font=fallback_ea_font,
                    lang="en-US",
                )
            )
            t = etree.SubElement(r, _a("t"))
            t.text = fallback_text
            p_parent.replace(first, r)
        for extra in a14_nodes[1:]:
            ep = extra.getparent()
            if ep is not None:
                ep.remove(extra)
    else:
        for node in a14_nodes:
            p_parent = node.getparent()
            if p_parent is None:
                continue
            plain = _extract_omml_plain_text(node)
            r = etree.Element(_a("r"))
            r.append(
                _build_rpr(
                    size_pt=fallback_size_pt,
                    bold=False,
                    color="000000",
                    latin_font="Cambria Math",
                    ea_font=fallback_ea_font,
                    lang="en-US",
                )
            )
            t = etree.SubElement(r, _a("t"))
            t.text = plain
            p_parent.replace(node, r)

    alt = etree.Element(_mc("AlternateContent"), nsmap={"mc": MC_NS})
    choice = etree.SubElement(
        alt,
        _mc("Choice"),
        nsmap={"a14": A14_NS},
        Requires="a14",
    )
    choice.append(sp_choice)
    fallback = etree.SubElement(alt, _mc("Fallback"))
    fallback.append(sp_fallback)

    parent.remove(sp)
    parent.insert(idx, alt)
    return alt


__all__ = [
    "m_run",
    "m_frac",
    "m_sup",
    "m_sub",
    "m_subsup",
    "m_rad",
    "m_nary",
    "m_delim",
    "m_matrix",
    "m_accent",
    "m_func",
    "m_eqarr",
    "append_omml_to_paragraph",
    "append_mixed_runs",
    "wrap_shape_with_fallback",
]
