"""Set page breaks and per-page ribbon text boxes in a Trask A4 CV (banner layout).

The banner layout (templates/Trask_CV_template_A4*.docx) has no page header. Page 1 starts with a
spacer paragraph that anchors two text boxes: "Banner" (full page width at the top: name, position,
logo) and "Ribbon p1" (left side under the banner: the "At a glance" facts). A text box stays on the
page of its anchor paragraph, so every further page needs its own copy of the ribbon anchored in that
page's first paragraph, and that paragraph needs a forced page break so the copy can't slide to
another page.

This tool does exactly that, using the layout simulation from tools/layout_sim.py:
  1. removes old ribbon copies (Ribbon p2, p3, ...) and old "page break before" flags,
  2. walks the simulated pages; where a page overflows it forces a page break before the start of
     the block that overflows (an employer headline or project title within the last 3 cm is
     preferred, so a heading is never left alone at the bottom of a page),
  3. anchors a full-height copy of "Ribbon p1" in the first paragraph of every further page.

Run it after every content change of a multi-page CV (also fine for 1-page CVs: it then only
removes stale copies):
  python -I tools/cv_pages.py <in.docx> <out.docx>
Then check the result with tools/layout_sim.py.
"""
import copy
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_sim as ls  # noqa: E402
from docx.oxml import parse_xml, OxmlElement  # noqa: E402
from docx.oxml.ns import qn, nsdecls  # noqa: E402

PAGE_W, PAGE_H = 11906, 16838
TOP_MARGIN = 567
RIBBON_W = 3800
BANNER_H = 1700
BODY_START = BANNER_H + 340          # where body text starts on page 1 (twips from page top)
FILL = 'F2F6FF'                      # ribbon (light blue)
BANNER_FILL = '002233'               # banner on page 1 (dark navy; name, position and logo are white)
EMU = 635
PREFER_HEADING_WITHIN = 1700         # twips: break before a heading if it is this close to the end
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'


def box_run(name, docpr_id, x, y, w, h, insets, paragraphs, behind=True, fill=None, v_anchor='t'):
    """A w:r holding an anchored text box positioned relative to the page.
    Ribbon: fill FILL (light blue), top-aligned. Banner: fill BANNER_FILL (dark navy, white text), v_anchor 'ctr'."""
    fill = fill or FILL
    l, t, r, b = (v * EMU for v in insets)
    cx, cy = w * EMU, h * EMU
    xml = f'''
<w:r {nsdecls('w')}><w:rPr><w:sz w:val="2"/></w:rPr>
 <mc:AlternateContent xmlns:mc="{MC}">
  <mc:Choice Requires="wps" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
   <w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{251658240 + docpr_id}"
       behindDoc="{1 if behind else 0}" locked="1" layoutInCell="1" allowOverlap="1">
     <wp:simplePos x="0" y="0"/>
     <wp:positionH relativeFrom="page"><wp:posOffset>{x * EMU}</wp:posOffset></wp:positionH>
     <wp:positionV relativeFrom="page"><wp:posOffset>{y * EMU}</wp:posOffset></wp:positionV>
     <wp:extent cx="{cx}" cy="{cy}"/>
     <wp:effectExtent l="0" t="0" r="0" b="0"/>
     <wp:wrapNone/>
     <wp:docPr id="{docpr_id}" name="{name}"/>
     <wp:cNvGraphicFramePr/>
     <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
       <wps:wsp>
        <wps:cNvSpPr txBox="1"/>
        <wps:spPr>
         <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
         <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
         <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
         <a:ln><a:noFill/></a:ln>
        </wps:spPr>
        <wps:txbx><w:txbxContent/></wps:txbx>
        <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="{l}" tIns="{t}" rIns="{r}" bIns="{b}"
           anchor="{v_anchor}" anchorCtr="0"><a:noAutofit/></wps:bodyPr>
       </wps:wsp>
      </a:graphicData>
     </a:graphic>
    </wp:anchor>
   </w:drawing>
  </mc:Choice>
  <mc:Fallback/>
 </mc:AlternateContent>
</w:r>'''
    run = parse_xml(xml)
    txbx = run.find('.//' + qn('w:txbxContent'))
    for p in paragraphs:
        txbx.append(p)
    return run


def next_docpr_id(d):
    ids = [int(e.get('id')) for e in d.element.body.iter(ls.WP + 'docPr')]
    return max(ids + [1000]) + 1


def _run_of(anchor):
    el = anchor
    while el.tag != qn('w:r'):
        el = el.getparent()
    return el


def _set_flag(pPr, tag, on):
    el = pPr.find(qn(tag))
    if not on:
        if el is not None:
            pPr.remove(el)
        return
    if el is None:
        el = OxmlElement(tag)
        # schema order: pStyle, keepNext, keepLines, pageBreakBefore, ...
        pos = 0
        for i, child in enumerate(pPr):
            if child.tag in (qn('w:pStyle'), qn('w:keepNext'), qn('w:keepLines')):
                pos = i + 1
        pPr.insert(pos, el)


def paginate(d):
    body = d.element.body
    # 1. remove stale ribbon copies and forced breaks
    for anchor in list(body.iter(ls.WP + 'anchor')):
        name = anchor.find(ls.WP + 'docPr').get('name')
        if re.fullmatch(r'Ribbon p(\d+)', name) and name != 'Ribbon p1':
            run = _run_of(anchor)
            run.getparent().remove(run)
    for p in body.findall(qn('w:p')):
        if p.pPr is not None:
            _set_flag(p.pPr, 'w:pageBreakBefore', False)

    # 2. force a break wherever a page overflows
    lo, page = 1, 1
    while True:
        ps, lay, usable = ls.body_layout(d)
        over = next((i for i, x in enumerate(lay) if x['end_page'] > page), None)
        if over is None:
            break
        j = over
        while j > lo and lay[j - 1]['m']['keep_next']:
            j -= 1                                   # start of the keep-with-next chain
        best = j
        if not lay[j]['m']['keep_next']:             # j is body text (e.g. a bullet): prefer a heading above
            for k in range(j - 1, lo, -1):
                if lay[k]['page'] != page or usable - lay[k]['top'] > PREFER_HEADING_WITHIN:
                    break
                if lay[k]['m']['keep_next'] and not lay[k - 1]['m']['keep_next']:
                    best = k
                    break
        if best <= lo:
            best = over                              # block longer than a page: break where it overflows
        _set_flag(ps[best]._p.get_or_add_pPr(), 'w:pageBreakBefore', True)
        lo, page = best, page + 1

    # 3. a full-height ribbon copy in the first paragraph of every further page
    p1 = next(a for a in body.iter(ls.WP + 'anchor') if a.find(ls.WP + 'docPr').get('name') == 'Ribbon p1')
    p1_run = _run_of(p1)
    n = 1
    for p in body.findall(qn('w:p')):
        if p.pPr is None or p.pPr.find(qn('w:pageBreakBefore')) is None:
            continue
        n += 1
        run = copy.deepcopy(p1_run)
        anchor = run.find('.//' + ls.WP + 'anchor')
        doc_pr = anchor.find(ls.WP + 'docPr')
        doc_pr.set('name', f'Ribbon p{n}')
        doc_pr.set('id', str(next_docpr_id(d)))
        anchor.find(ls.WP + 'positionV').find(ls.WP + 'posOffset').text = '0'
        anchor.find(ls.WP + 'extent').set('cy', str(PAGE_H * EMU))
        anchor.find('.//' + ls.A + 'ext').set('cy', str(PAGE_H * EMU))
        anchor.find('.//' + ls.WPS + 'bodyPr').set('tIns', str(TOP_MARGIN * EMU))
        p.pPr.addnext(run)
    return n


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    doc = ls.open_doc(sys.argv[1])
    pages = paginate(doc)
    doc.save(sys.argv[2])
    print(f'{pages} page(s); saved {sys.argv[2]}')
