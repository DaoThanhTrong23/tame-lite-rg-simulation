from lxml import etree
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

def _m(tag):
    return etree.Element(f"{{{M_NS}}}{tag}")

def _w(tag):
    return etree.Element(f"{{{W_NS}}}{tag}")

def _append_all(parent, elems):
    if elems is None:
        return
    if not isinstance(elems, (list, tuple)):
        elems = [elems]
    for el in elems:
        if isinstance(el, str):
            parent.append(mr(el))
        else:
            parent.append(el)

def mr(text, normal=False, size_pt=11, bold=False):
    """Create a native OMML math run <m:r>."""
    r = _m("r")
    if normal:
        mrPr = _m("rPr")
        mrPr.append(_m("nor"))
        r.append(mrPr)
    wrPr = _w("rPr")
    rFonts = _w("rFonts")
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(f"{{{W_NS}}}{attr}", "Cambria Math")
    wrPr.append(rFonts)
    if bold:
        wrPr.append(_w("b"))
    sz_val = str(int(round(size_pt * 2)))
    sz = _w("sz")
    sz.set(f"{{{W_NS}}}val", sz_val)
    szCs = _w("szCs")
    szCs.set(f"{{{W_NS}}}val", sz_val)
    wrPr.append(sz)
    wrPr.append(szCs)
    r.append(wrPr)

    t = _m("t")
    t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    r.append(t)
    return r

def mtxt(text, size_pt=11):
    """Upright text inside OMML (Vietnamese words, function names, text subscripts)."""
    return mr(text, normal=True, size_pt=size_pt)

def msub(base, sub):
    el = _m("sSub")
    e = _m("e")
    _append_all(e, base)
    s = _m("sub")
    _append_all(s, sub)
    el.append(e)
    el.append(s)
    return el

def msup(base, sup):
    el = _m("sSup")
    e = _m("e")
    _append_all(e, base)
    sp = _m("sup")
    _append_all(sp, sup)
    el.append(e)
    el.append(sp)
    return el

def msubsup(base, sub, sup):
    el = _m("sSubSup")
    e = _m("e")
    _append_all(e, base)
    s = _m("sub")
    _append_all(s, sub)
    sp = _m("sup")
    _append_all(sp, sup)
    el.append(e)
    el.append(s)
    el.append(sp)
    return el

def mfrac(num, den):
    el = _m("f")
    n = _m("num")
    _append_all(n, num)
    d = _m("den")
    _append_all(d, den)
    el.append(n)
    el.append(d)
    return el

def macc(base, chr_val="\u0302"):
    """Native OMML accent (<m:acc>), e.g. hat (\u0302) or bar (\u0304)."""
    el = _m("acc")
    accPr = _m("accPr")
    c = _m("chr")
    c.set(f"{{{M_NS}}}val", chr_val)
    accPr.append(c)
    el.append(accPr)
    e = _m("e")
    _append_all(e, base)
    el.append(e)
    return el

def mbar(base):
    """Native OMML top bar (<m:bar>)."""
    el = _m("bar")
    barPr = _m("barPr")
    pos = _m("pos")
    pos.set(f"{{{M_NS}}}val", "top")
    barPr.append(pos)
    el.append(barPr)
    e = _m("e")
    _append_all(e, base)
    el.append(e)
    return el

def mdelim(inner, beg="(", end=")"):
    el = _m("d")
    dPr = _m("dPr")
    b = _m("begChr")
    b.set(f"{{{M_NS}}}val", beg)
    eChr = _m("endChr")
    eChr.set(f"{{{M_NS}}}val", end)
    dPr.append(b)
    dPr.append(eChr)
    el.append(dPr)
    e = _m("e")
    _append_all(e, inner)
    el.append(e)
    return el

def mcases(rows):
    """Build a native left-curly-brace piecewise matrix { ... } with 2 left-aligned columns."""
    mat = _m("m")
    mPr = _m("mPr")
    mcs = _m("mcs")
    mc = _m("mc")
    mcPr = _m("mcPr")
    cnt = _m("count")
    cnt.set(f"{{{M_NS}}}val", "2")
    jc = _m("mcJc")
    jc.set(f"{{{M_NS}}}val", "left")
    mcPr.append(cnt)
    mcPr.append(jc)
    mc.append(mcPr)
    mcs.append(mc)
    mPr.append(mcs)
    rSpRule = _m("rSpRule")
    rSpRule.set(f"{{{M_NS}}}val", "3")
    rSp = _m("rSp")
    rSp.set(f"{{{M_NS}}}val", "140")
    mPr.append(rSpRule)
    mPr.append(rSp)
    mat.append(mPr)

    for left_elems, right_elems in rows:
        mr_row = _m("mr")
        e1 = _m("e")
        _append_all(e1, left_elems)
        e2 = _m("e")
        _append_all(e2, right_elems)
        mr_row.append(e1)
        mr_row.append(e2)
        mat.append(mr_row)

    return mdelim([mat], beg="{", end="")

def omath(elems):
    """Wrap elements in a native <m:oMath> node."""
    om = _m("oMath")
    _append_all(om, elems)
    return om

def append_inline_math(p, elems):
    """Append an inline native Word OMML equation directly into paragraph p."""
    p._p.append(omath(elems))

def add_display_equation(doc, elems, eq_num=None, before=6, after=6, content_width_cm=14.5):
    """Add a centered native Word OMML display equation with a right-aligned equation number (1), (2)..."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.right_indent = Cm(0)

    # Center tab at middle of text area, Right tab at right margin
    p.paragraph_format.tab_stops.add_tab_stop(Cm(content_width_cm / 2.0), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(content_width_cm), WD_TAB_ALIGNMENT.RIGHT)

    r_tab1 = p.add_run("\t")
    r_tab1.font.name = "Times New Roman"
    r_tab1.font.size = Pt(11)

    p._p.append(omath(elems))

    if eq_num:
        r_tab2 = p.add_run("\t" + eq_num)
        r_tab2.font.name = "Times New Roman"
        r_tab2.font.size = Pt(11)
    return p
