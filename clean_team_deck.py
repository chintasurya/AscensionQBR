"""Clean the team's Ascension PI-1 QBR deck without changing its content or speaker notes.

    python clean_team_deck.py in.pptx out.pptx

- Fonts: every run in Trenda IG Text (Light kept); theme fonts set to Trenda IG Text.
- Header and footer on every content slide, as on the Metrics Dashboard slide: "Insight Global | Managed Talent
  Services" and the section label top left, Ascension logo top right, IG logo bottom left,
  "Insight Global x Ascension | FY27 Q1 QBR" and the page number bottom right.
- Layout fixes: agenda rows aligned, titles kept on one line, overlapping text fixed.
"""
import copy
import io
import re
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "IGPPT" / "igppt" / "scripts"))   # IGPPT repo next to this one
import ig_metrics  # noqa: E402  (Trenda character widths, shared with IGPPT)

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": A, "p": P}
FONT, LIGHT = "Trenda IG Text", "Trenda IG Text Light"
E = 914400
CONTENT = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19, 20]   # 1, 13 title; 21 closing
FOOTER_TEXT = "Insight Global  ×  Ascension   |   FY27 Q1 QBR"
log = []


def inch(v):
    return v / E


def texts(sh):
    return sh.text_frame.text if sh.has_text_frame else ""


# ---------------------------------------------------------------- fonts
def fix_fonts(prs):
    for part in prs.part.package.iter_parts():
        if re.match(r"/ppt/theme/theme\d+\.xml", str(part.partname)):
            blob = part.blob.decode("utf-8")
            new = re.sub(r'(<a:(?:majorFont|minorFont)><a:latin typeface=")[^"]*"', r'\1%s"' % FONT, blob)
            if new != blob:
                part._blob = new.encode("utf-8")
                log.append(f"theme fonts set to {FONT} in {part.partname}")
    changed = 0
    for i, s in enumerate(prs.slides, 1):
        roots = [s._element] + [gf.chart._chartSpace for gf in s.shapes if getattr(gf, "has_chart", False) and gf.has_chart]
        for root in roots:
            for tag in ("rPr", "endParaRPr", "defRPr"):
                for rpr in root.iter(f"{{{A}}}{tag}"):
                    lat = rpr.find("a:latin", NS)
                    face = lat.get("typeface") if lat is not None else None
                    if face in (FONT, LIGHT):
                        continue
                    if face == "Trenda IG Text Bold":
                        rpr.set("b", "1")
                    if lat is None:
                        lat = etree.Element(f"{{{A}}}latin")
                        # latin must come after fill/effect elements and before ea/cs/sym/hlink
                        anchor = None
                        for name in ("ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"):
                            anchor = rpr.find(f"a:{name}", NS)
                            if anchor is not None:
                                break
                        if anchor is not None:
                            anchor.addprevious(lat)
                        else:
                            rpr.append(lat)
                    lat.set("typeface", FONT)
                    changed += 1
    log.append(f"{changed} text runs set to {FONT}")


# ---------------------------------------------------------------- text that overlaps
def bake_autofit(prs):
    """Shrink-on-overflow text is stored at full size with a scale PowerPoint applies on screen. Store the size
    PowerPoint actually shows, and restore normal line spacing where lines were squeezed together."""
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            body = sh.text_frame._txBody
            bp = body.find("a:bodyPr", NS)
            fit = bp.find("a:normAutofit", NS) if bp is not None else None
            scale = int(fit.get("fontScale", "100000")) / 100000 if fit is not None else 1.0
            if fit is not None and (fit.get("fontScale") or fit.get("lnSpcReduction")):
                for rpr in body.iter(f"{{{A}}}rPr", f"{{{A}}}endParaRPr"):
                    if rpr.get("sz"):
                        rpr.set("sz", str(max(800, int(round(int(rpr.get("sz")) * scale / 50.0) * 50))))
                fit.attrib.pop("fontScale", None)
                fit.attrib.pop("lnSpcReduction", None)
                log.append(f"slide {i}: '{texts(sh)[:30]}' stored at its shown size")
            for ln in body.iter(f"{{{A}}}lnSpc"):
                pct = ln.find("a:spcPct", NS)
                if pct is not None and int(pct.get("val")) < 85000:
                    pct.set("val", "100000")
                    log.append(f"slide {i}: line spacing restored on '{texts(sh)[:30]}'")


def fit_titles(prs):
    for i, s in enumerate(prs.slides, 1):
        if i not in CONTENT:
            continue
        t = s.shapes.title
        if t is None or not t.text_frame.text.strip():
            continue
        runs = [r for p in t.text_frame.paragraphs for r in p.runs]
        size = max((r.font.size.pt for r in runs if r.font.size), default=40)
        width = inch(t.width) - 0.15
        new = size
        while new > 24 and ig_metrics.lines_needed(t.text_frame.text, width, new, "bold") > 1:
            new -= 2
        if new < size:
            for r in runs:
                r.font.size = Pt(new)
            log.append(f"slide {i}: title kept on one line ({size:g} to {new:g} pt)")


# ---------------------------------------------------------------- header and footer
def find(slide, pred):
    return [sh for sh in slide.shapes if pred(sh)]


def is_header1(sh):
    return texts(sh).strip().lower().startswith("insight global |") or texts(sh).lower().startswith("insight global | managed")


def is_footer(sh):
    return "×" in texts(sh) and "Ascension" in texts(sh) and inch(sh.top) > 6.9


def is_asc_logo(sh):
    return sh.shape_type == 13 and inch(sh.left) > 10 and inch(sh.top) < 0.8


def is_ig_logo(sh):
    return sh.shape_type == 13 and inch(sh.top) > 6.9 and inch(sh.left) < 1.2


def is_page_no(sh):
    return sh.has_text_frame and inch(sh.left) > 12 and inch(sh.top) > 6.9 and texts(sh).strip().isdigit()


def set_number(sh, n):
    """Page numbers are text or slide-number fields; set the visible text either way."""
    ts = list(sh._element.iter(f"{{{A}}}t"))
    ts[0].text = str(n)
    for t in ts[1:]:
        t.text = ""


def is_eyebrow(sh):
    return sh.is_placeholder and sh.placeholder_format.idx == 21


def header_footer(prs):
    ref = prs.slides[18]                                   # slide 19: the team's header line as a text box
    h1 = next(sh for sh in ref.shapes if is_header1(sh) and not sh.is_placeholder)
    foot = next(sh for sh in prs.slides[13].shapes if is_footer(sh))
    asc = next(sh for sh in prs.slides[13].shapes if is_asc_logo(sh))
    ig = next(sh for sh in prs.slides[13].shapes if is_ig_logo(sh))
    pno = next(sh for sh in prs.slides[13].shapes if is_page_no(sh))
    asc_blob, ig_blob = asc.image.blob, ig.image.blob

    for i in CONTENT:
        s = prs.slides[i - 1]
        tree = s.shapes._spTree
        added = []
        # header line 1 and the section label under it
        if not find(s, is_header1):
            tree.append(copy.deepcopy(h1._element)); added.append("header")
        for sh in find(s, is_eyebrow):
            if "\n" not in texts(sh) and not texts(sh).lower().startswith("insight global") and abs(inch(sh.top) - 0.48) > 0.01:
                x, w, h = sh.left, sh.width, sh.height      # read first: a placeholder inherits its position
                sh.left, sh.top, sh.width, sh.height = x, Inches(0.48), w, h
        for sh in s.shapes:   # slide 20 has its section label as a plain text box
            if (not sh.is_placeholder and sh.has_text_frame and 0.3 < inch(sh.top) < 0.5 and inch(sh.left) < 1
                    and texts(sh).isupper()):
                sh.top = Inches(0.48); sh.left = Inches(0.56)
        # Ascension logo top right
        if not find(s, is_asc_logo):
            s.shapes.add_picture(io.BytesIO(asc_blob), asc.left, asc.top, asc.width, asc.height); added.append("Ascension logo")
        # IG logo bottom left
        if not find(s, is_ig_logo):
            s.shapes.add_picture(io.BytesIO(ig_blob), ig.left, ig.top, ig.width, ig.height); added.append("IG logo")
        # footer text: replace any variant with the team's standard one
        for sh in find(s, is_footer):
            if texts(sh) != FOOTER_TEXT or sh.left != foot.left or sh.top != foot.top:
                sh._element.getparent().remove(sh._element)
        if not find(s, is_footer):
            tree.append(copy.deepcopy(foot._element)); added.append("footer")
        # page number
        nums = find(s, is_page_no)
        if not nums:
            el = copy.deepcopy(pno._element); tree.append(el)
            new = s.shapes[-1]
            set_number(new, i); added.append("page number")
        else:
            for sh in nums:
                sh.left, sh.top = pno.left, pno.top
                if sh.text_frame.text.strip() != str(i):
                    set_number(sh, i)
        if added:
            log.append(f"slide {i}: added {', '.join(added)}")


def agenda_slide(prs):
    """Slide 2: show the layout's gradient as a picture so the layout's white IG logo can be hidden in favour of the
    standard footer, and line the right column's rows up with the left column's."""
    s = prs.slides[1]
    lay = s.slide_layout
    bg = next(sh for sh in lay.shapes if sh.shape_type == 13 and sh.width > Inches(13))
    pic = s.shapes.add_picture(io.BytesIO(bg.image.blob), bg.left, bg.top, bg.width, bg.height)
    el = pic._element; el.getparent().remove(el); s.shapes._spTree.insert(2, el)
    s._element.set("showMasterSp", "0")
    by_id = {sh.shape_id: sh for sh in s.shapes}
    cards = [sh for sh in s.shapes if sh.name.startswith("Agenda Card")]
    left = sorted([c for c in cards if inch(c.left) < 3], key=lambda c: c.top)
    right = sorted([c for c in cards if inch(c.left) > 6], key=lambda c: c.top)
    moves = []
    for k, card in enumerate(right):
        dy = left[k].top - card.top
        group = [card] + [by_id[card.shape_id + d] for d in (1, 2) if card.shape_id + d in by_id]
        assert group[1].name.startswith("Badge") and group[2].name.startswith("Agenda Item"), group
        moves.append((group, dy))
    for group, dy in moves:
        for sh in group:
            sh.top = sh.top + dy
    log.append("slide 2: agenda rows aligned across both columns; gradient kept, IG footer logo standardised")


def small_fixes(prs):
    s6 = prs.slides[5]
    for sh in s6.shapes:
        if texts(sh).strip() == "COMPLETED":
            sh.text_frame.paragraphs[0].runs[0].text = "COMPLETE"
            log.append("slide 6: tracker label 'COMPLETED' matches the other 'COMPLETE' labels")
    s15 = prs.slides[14]
    num = next(sh for sh in s15.shapes if texts(sh).strip() == "1,700")
    lab = next(sh for sh in s15.shapes if texts(sh).strip() == "Patients supported")
    sub = next(sh for sh in s15.shapes if texts(sh).strip().startswith("Production CHF"))
    card = next(sh for sh in s15.shapes if sh.shape_type == 1 and sh.left <= sub.left and sh.left + sh.width >= sub.left + sub.width
                and sh.top <= num.top and sh.top + sh.height >= sub.top)
    lab.left = num.left + Inches(ig_metrics.text_width("1,700", 24, "bold") + 0.12)
    lab.width = card.left + card.width - lab.left - Inches(0.1)
    log.append("slide 15: '1,700' no longer runs into 'Patients supported'")
    s19 = prs.slides[18]
    for sh in s19.shapes:   # one bullet size for the slide, small enough that both columns fit their cards
        if sh.has_text_frame and any(pp.text.strip() for pp in sh.text_frame.paragraphs) and 3.5 < inch(sh.top) < 6.9 \
                and sh.name in ("Text 6", "TextBox 10", "TextBox 33"):
            for rpr in sh.text_frame._txBody.iter(f"{{{A}}}rPr"):
                rpr.set("sz", "1400")
    for sh in s19.shapes:
        if sh.name == "Text 6" and sh.has_text_frame:
            bp = sh.text_frame._txBody.find("a:bodyPr", NS)
            fit = bp.find("a:normAutofit", NS)
            if fit is not None:
                bp.remove(fit)
            paras = [p.text for p in sh.text_frame.paragraphs if p.text.strip()]
            need = ig_metrics.text_height(paras, inch(sh.width) - 0.3, 14, para_gap=0.55) + 0.06
            sh.top, sh.height = Inches(3.7), Inches(need)
            bottom = sh.top + sh.height
            for other in s19.shapes:   # the next heading in the same column and the bullets under it
                if other.has_text_frame and abs(other.left - sh.left) < Inches(0.4) and other.top > sh.top and other is not sh:
                    if other.top < bottom + Inches(0.05):
                        shift = bottom + Inches(0.05) - other.top
                        for o in s19.shapes:
                            if o.has_text_frame and abs(o.left - sh.left) < Inches(0.4) and o.top >= other.top:
                                o.top = o.top + shift
                        break
    named = {sh.name: sh for sh in s19.shapes}
    for head, body in (("TextBox 8", "TextBox 10"), ("TextBox 16", "TextBox 33")):   # Quality / Stability bullets
        if head in named and body in named:
            named[body].top = named[head].top + named[head].height
    log.append("slide 19: bullets under each heading sit inside their cards at one size (14 pt)")
    # slide 20: title in line with the other slides' titles
    s20 = prs.slides[19]
    t = next(sh for sh in s20.shapes if texts(sh).strip() == "Consultant Attrition")
    t.left, t.width = Inches(0.56), Inches(12.08)
    for p in t.text_frame.paragraphs:
        p.alignment = 2   # centre
    log.append("slide 20: title centred like the other slide titles")


def main():
    src, out = sys.argv[1], sys.argv[2]
    prs = Presentation(src)
    notes_before = [s.notes_slide.notes_text_frame.text if s.has_notes_slide else "" for s in prs.slides]
    agenda_slide(prs)
    header_footer(prs)
    bake_autofit(prs)
    fit_titles(prs)
    small_fixes(prs)
    fix_fonts(prs)
    notes_after = [s.notes_slide.notes_text_frame.text if s.has_notes_slide else "" for s in prs.slides]
    assert notes_before == notes_after, "speaker notes changed"
    prs.save(out)
    print("\n".join(log))


if __name__ == "__main__":
    main()
