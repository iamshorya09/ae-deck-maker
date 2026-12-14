"""
Shared helpers for the Zenskar deck-branding skill.

Two jobs live here:
  1. copy_slide_from()   - pull a template slide out of the master deck into a
     target deck, keeping its exact layout/formatting (job 2: "create a new
     slide within the design system").
  2. apply_branding()    - walk every text run in a deck and snap font/color
     to the brand kit (job 1: "brand an existing deck").

python-pptx has no native cross-presentation slide copy, so copy_slide_from
does it at the XML level: deep-copy the slide's shape tree, then re-point
every image/media relationship at a newly created relationship in the
destination part so embedded pictures don't break.
"""
import copy
import io
import re
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

# --- brand kit constants (mirror brand-kit/brand-guidelines.md) ---

BRAND_FONT = "Figtree"
BRAND_FONT_WEIGHTS = {
    "light": "Figtree Light",
    "normal": "Figtree",
    "medium": "Figtree Medium",
    "semibold": "Figtree SemiBold",
    "bold": "Figtree ExtraBold",
}

BRAND_COLORS = {
    "dark_blue": "0D1D42",
    "slate_gray": "555E7B",
    "indigo": "4649E5",
    "purple": "6C5CE7",
    "white": "FFFFFF",
    "body_dark": "1A1F36",
}
_BRAND_HEX_SET = set(BRAND_COLORS.values())

HEADER_SIZE_BUCKETS = [72, 45, 40, 32]  # bold/header-role text
BODY_SIZE_BUCKETS = [22, 17, 15, 12]    # normal-weight body/description text


def _nearest_size(pt_value, is_bold=False):
    """Snap to the nearest brand size, but only within the bucket tier that
    matches the run's role (bold -> header tier, normal -> body tier).
    Distance-only snapping (ignoring bold) will happily "round down" a 24pt
    bold header into the 22pt *description* bucket since 22 is numerically
    closer than 32 — wrong result, since bold at that size is a header in
    every observed case in the master deck. Tier-first avoids that."""
    buckets = HEADER_SIZE_BUCKETS if is_bold and pt_value >= 20 else BODY_SIZE_BUCKETS
    return min(buckets, key=lambda b: abs(b - pt_value))


def _nearest_brand_color(rgb_hex):
    """Snap an arbitrary hex color to the nearest brand-palette color by
    simple RGB distance. Good enough for a heuristic branding pass."""
    if rgb_hex.upper() in _BRAND_HEX_SET:
        return rgb_hex.upper()
    r1, g1, b1 = int(rgb_hex[0:2], 16), int(rgb_hex[2:4], 16), int(rgb_hex[4:6], 16)
    best, best_dist = None, None
    for hexval in _BRAND_HEX_SET:
        r2, g2, b2 = int(hexval[0:2], 16), int(hexval[2:4], 16), int(hexval[4:6], 16)
        dist = (r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2
        if best_dist is None or dist < best_dist:
            best, best_dist = hexval, dist
    return best


def apply_branding(pptx_path, out_path, report_path=None):
    """Job 1: re-brand an EXISTING, already-laid-out deck (fonts, sizes,
    colors) without breaking its layout.

    Font family and color are always safe to correct — they don't change
    how much space a run of text needs, so they can't cause overflow.

    Font SIZE is a different story: an AE's existing deck was already
    fitted to specific fixed-size boxes, tables, and multi-element
    compositions (icon + numeral groups, a title box sitting above a row of
    G2 badges, etc). Blindly snapping every run to the nearest brand-kit
    size bucket (e.g. bumping a 24pt bold header up to the 32pt bucket)
    grows the text and can push it past its box into whatever sits below —
    this shipped exactly that regression once already (cover-slide title
    overlapping the badge row, agenda numerals distorted inside their icon
    groups, a content slide overflowing past the bottom of the slide) and
    it's not acceptable to repeat now that real decks are going to real
    prospects. So sizes are only ever snapped DOWN or left alone — never
    enlarged — and never touched at all inside GROUP shapes or tables,
    where any single element's size change breaks a fixed composition."""
    prs = Presentation(pptx_path)
    changes = []

    def walk(shapes, slide_idx, in_group):
        for shape in shapes:
            if shape.shape_type == 6:  # GROUP
                walk(shape.shapes, slide_idx, in_group=True)
                continue
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if not run.text.strip():
                        continue
                    f = run.font
                    before = (f.name, f.size.pt if f.size else None)

                    # snap font family -> nearest Figtree weight (always safe)
                    if f.name and "figtree" not in f.name.lower():
                        new_name = BRAND_FONT_WEIGHTS["bold"] if f.bold else BRAND_FONT
                        f.name = new_name

                    # size: never enlarge, never touch inside a group/icon composition
                    if f.size and not in_group:
                        snapped = _nearest_size(f.size.pt, is_bold=bool(f.bold))
                        if snapped < f.size.pt:
                            f.size = Pt(snapped)

                    # snap color to nearest brand color (always safe)
                    try:
                        if f.color and f.color.type is not None:
                            hexval = str(f.color.rgb)
                            snapped_color = _nearest_brand_color(hexval)
                            if snapped_color != hexval.upper():
                                f.color.rgb = RGBColor.from_string(snapped_color)
                    except Exception:
                        pass

                    after = (f.name, f.size.pt if f.size else None)
                    if before != after:
                        changes.append(
                            f"slide {slide_idx+1}: {before} -> {after} :: {run.text[:40]!r}"
                        )

    for i, slide in enumerate(prs.slides):
        walk(slide.shapes, i, in_group=False)
        # tables: font family + color only, via the same safe rules, size untouched
        for shape in slide.shapes:
            if not shape.has_table:
                continue
            for row in shape.table.rows:
                for cell in row.cells:
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs:
                            if not run.text.strip():
                                continue
                            f = run.font
                            before = (f.name, None)
                            if f.name and "figtree" not in f.name.lower():
                                f.name = BRAND_FONT_WEIGHTS["bold"] if f.bold else BRAND_FONT
                            try:
                                if f.color and f.color.type is not None:
                                    hexval = str(f.color.rgb)
                                    snapped_color = _nearest_brand_color(hexval)
                                    if snapped_color != hexval.upper():
                                        f.color.rgb = RGBColor.from_string(snapped_color)
                            except Exception:
                                pass
                            after = (f.name, None)
                            if before != after:
                                changes.append(
                                    f"slide {i+1} (table): {before[0]} -> {after[0]} :: {run.text[:40]!r}"
                                )

    prs.save(out_path)
    if report_path:
        with open(report_path, "w") as f:
            f.write("\n".join(changes) if changes else "No changes needed — already on-brand.")
    return changes


def _clone_rel_and_remap(src_part, dest_part, xml_element):
    """Copy every r:embed/r:id relationship referenced inside xml_element
    from src_part into dest_part, rewriting the ids in xml_element to match.

    Image relationships are special-cased through get_or_add_image_part:
    relate_to()-ing the foreign part object directly would carry over its
    original partname (e.g. "image17.png"), which can collide with an
    unrelated part already using that name in the destination package and
    produce a corrupt pptx with two zip entries at the same path."""
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    IMAGE_RELTYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    for attr_name in ("embed", "link", "id"):
        for el in xml_element.iter():
            rid = el.get(f"{{{r_ns}}}{attr_name}")
            if not rid:
                continue
            if rid not in src_part.rels:
                continue
            src_rel = src_part.rels[rid]
            if src_rel.is_external:
                # e.g. a hyperlink run ("Calculate your ROI →") pointing at
                # a URL, not an internal part — relate_to needs is_external
                # for these or it asserts.
                new_rid = dest_part.relate_to(src_rel.target_ref, src_rel.reltype, is_external=True)
            elif src_rel.reltype == IMAGE_RELTYPE:
                target_part = src_rel._target
                _, new_rid = dest_part.get_or_add_image_part(io.BytesIO(target_part.blob))
            else:
                target_part = src_rel._target
                new_rid = dest_part.relate_to(target_part, src_rel.reltype)
            el.set(f"{{{r_ns}}}{attr_name}", new_rid)


def copy_slide_from(master_path, slide_number, dest_prs, blank_layout_index=6):
    """Job 2: copy slide `slide_number` (1-indexed) out of master_path's deck
    into dest_prs (an already-open Presentation object). Returns the new slide.
    """
    src_prs = Presentation(master_path)
    src_slide = src_prs.slides[slide_number - 1]

    layouts = dest_prs.slide_layouts
    layout = layouts[blank_layout_index] if len(layouts) > blank_layout_index else layouts[-1]
    new_slide = dest_prs.slides.add_slide(layout)

    # strip whatever placeholders the blank layout injected
    for shape in list(new_slide.shapes):
        shape._element.getparent().remove(shape._element)

    # copy background fill/reference if the source slide defines one
    # (p:bg lives at p:sld/p:cSld/p:bg, two levels down — not a direct
    # child of the slide root, so this must search, not just find())
    src_bg = src_slide._element.find(f".//{qn('p:bg')}")
    if src_bg is not None:
        bg_copy = copy.deepcopy(src_bg)
        _clone_rel_and_remap(src_slide.part, new_slide.part, bg_copy)
        cSld = new_slide._element.find(qn("p:cSld"))
        existing_bg = cSld.find(qn("p:bg"))
        if existing_bg is not None:
            cSld.remove(existing_bg)
        cSld.insert(0, bg_copy)

    # deep-copy every shape and remap its relationships (images etc.)
    for shape in src_slide.shapes:
        el_copy = copy.deepcopy(shape._element)
        _clone_rel_and_remap(src_slide.part, new_slide.part, el_copy)
        new_slide.shapes._spTree.append(el_copy)

    return new_slide


def scale_shapes_by_ratio(shapes, ratio_w, ratio_h):
    """Scale every shape's position and size by (ratio_w, ratio_h) from the
    origin (0,0) — the correct fix when an entire slide was authored at a
    different native canvas size than the deck it's being copied into.
    AE decks are frequently authored smaller than the master deck's
    13.33x7.5in canvas (e.g. 10x5.62in, same 16:9 aspect ratio) — copying
    shapes at their raw EMU coordinates without correcting for that leaves
    everything shrunk into the top-left corner of the larger destination
    canvas. Unlike scale_and_center_shapes, this does NOT add margins or
    re-center — positions that were flush with the old canvas edge stay
    flush with the new one, which matters for full-bleed background
    pictures (a bounding-box-fit-with-margins approach would wrongly inset
    them). Compute ratio_w/ratio_h as dest_slide_size / source_slide_size."""
    for s in shapes:
        s.left = Emu(int(s.left * ratio_w))
        s.top = Emu(int(s.top * ratio_h))
        s.width = Emu(int(s.width * ratio_w))
        s.height = Emu(int(s.height * ratio_h))


def scale_table_by_ratio(table_shape, ratio_w, ratio_h):
    """Table equivalent of scale_shapes_by_ratio — scales column widths,
    row heights, and the frame position by the same canvas-mismatch ratio
    (not the frame's own width/height, which is often stale — see
    scale_table_to_fill's docstring for why)."""
    table = table_shape.table
    for col in table.columns:
        col.width = Emu(int(col.width * ratio_w))
    for row in table.rows:
        row.height = Emu(int(row.height * ratio_h))
    table_shape.left = Emu(int(table_shape.left * ratio_w))
    table_shape.top = Emu(int(table_shape.top * ratio_h))


def scale_and_center_shapes(shapes, slide_width, slide_height, margin_in=0.3):
    """Uniformly scale + reposition a set of shapes that together form one
    precisely-aligned composite (e.g. a diagram built from a background
    picture, a foreground picture, small icon overlays, and text labels all
    positioned relative to each other). Scaling each shape independently
    would break that alignment; this applies the SAME affine transform
    (scale, then translate) to every shape, so relative positions are
    preserved exactly while the whole composite grows to fill the slide.

    Aspect ratio is preserved (the smaller of the width/height scale factors
    wins) and the result is centered in the available area."""
    lefts = [s.left for s in shapes]
    tops = [s.top for s in shapes]
    rights = [s.left + s.width for s in shapes]
    bottoms = [s.top + s.height for s in shapes]
    min_l, min_t = min(lefts), min(tops)
    bbox_w, bbox_h = max(rights) - min_l, max(bottoms) - min_t

    margin = Emu(int(margin_in * 914400))
    avail_w = slide_width - 2 * margin
    avail_h = slide_height - 2 * margin
    scale = min(avail_w / bbox_w, avail_h / bbox_h)

    new_w, new_h = bbox_w * scale, bbox_h * scale
    offset_l = margin + (avail_w - new_w) / 2 - min_l * scale
    offset_t = margin + (avail_h - new_h) / 2 - min_t * scale

    for s in shapes:
        s.left = Emu(int(s.left * scale + offset_l))
        s.top = Emu(int(s.top * scale + offset_t))
        s.width = Emu(int(s.width * scale))
        s.height = Emu(int(s.height * scale))


def scale_table_to_fill(table_shape, target_left_in, target_top_in, target_width_in, target_height_in):
    """Resize a table's columns/rows to actually fill a target area.

    Table graphic frames exported from Google Slides frequently carry a
    stale shape.width/height that doesn't match the real sum of column
    widths / row heights — the columns/rows are what actually render, so
    this scales THEM, not the frame's nominal size. Growing cells only adds
    padding around unchanged-size text, never causes overflow, so this is
    safe under the same "never enlarge text" rule as everything else here —
    only geometry moves, no font size changes."""
    table = table_shape.table
    cur_w = sum(c.width for c in table.columns)
    cur_h = sum(r.height for r in table.rows)

    target_w = Emu(int(target_width_in * 914400))
    target_h = Emu(int(target_height_in * 914400))
    scale_w = target_w / cur_w
    scale_h = target_h / cur_h

    for col in table.columns:
        col.width = Emu(int(col.width * scale_w))
    for row in table.rows:
        row.height = Emu(int(row.height * scale_h))

    table_shape.left = Emu(int(target_left_in * 914400))
    table_shape.top = Emu(int(target_top_in * 914400))
    table_shape.width = target_w
    table_shape.height = target_h


def replace_picture_blip(dest_part, picture_shape, image_bytes):
    """Swap a PICTURE shape's underlying image without touching its
    position, size, crop rectangle, or circular-mask geometry — all of
    that lives in the shape's own XML, separate from which image the blip
    relationship points at. Used to drop a specific person's real photo
    into a cover-slide template that was built around someone else's."""
    new_part, new_rid = dest_part.get_or_add_image_part(io.BytesIO(image_bytes))
    blip_fill = picture_shape._element.find(qn("p:blipFill"))
    blip = blip_fill.find(qn("a:blip"))
    blip.set(qn("r:embed"), new_rid)


def find_shapes_recursive(shapes, predicate):
    """Depth-first search through shapes AND nested groups for every shape
    matching predicate(shape) -> bool. Plain iteration over `slide.shapes`
    only sees top-level shapes — group contents (which is where most of
    this master deck's real text/photos actually live: team roster cards,
    testimonial quotes, presenter photos) are invisible without recursing
    into GROUP shapes explicitly."""
    found = []
    for shape in shapes:
        if predicate(shape):
            found.append(shape)
        if shape.shape_type == 6:  # GROUP
            found.extend(find_shapes_recursive(shape.shapes, predicate))
    return found


def set_cell_text_preserve_format(cell, new_text):
    """Set a table cell's text WITHOUT resetting its formatting.

    `cell.text_frame.text = "..."` (the obvious way) clears every paragraph
    and rebuilds a single default-formatted run — that silently strips
    whatever bold/size/color the original cell had. This shipped a visible
    bug once: three rows of a pricing table that were all originally bold
    labels ended up with two non-bold and one still-bold after an edit,
    because two cells went through the text-frame reset and one didn't.
    Setting the first existing run's text and clearing the rest keeps the
    first run's formatting intact instead."""
    tf = cell.text_frame
    first_para = tf.paragraphs[0]
    if not first_para.runs:
        tf.text = new_text  # empty cell, nothing to preserve
        return
    first_para.runs[0].text = new_text
    for run in first_para.runs[1:]:
        run.text = ""
    for extra_para in tf.paragraphs[1:]:
        for run in extra_para.runs:
            run.text = ""


def remove_slide(prs, index):
    """Delete slide `index` (0-indexed) from prs entirely — python-pptx has
    no public API for this. Used to build a deck that's ONLY newly-composed
    template slides: copy every needed slide from a source deck (appending
    to the end), then remove the original slides that came bundled with
    whatever presentation object you started from."""
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    rId = slides[index].get(qn("r:id"))
    prs.part.drop_rel(rId)
    xml_slides.remove(slides[index])


def set_slide_text(slide, replacements):
    """replacements: dict of {exact_original_text_substring: new_text_or_None}.

    Replaces EVERY occurrence of each key, not just the first — master-deck
    template slides sometimes repeat the exact same filler paragraph twice
    within one text box (a copy-paste artifact in the template itself), and
    stopping after the first match would leave that leftover filler text
    shipping into a real deck. A value of None means "delete this paragraph
    entirely" instead of substituting text — use it when a template has more
    repeated placeholder slots than you have real distinct content for,
    rather than padding out a point that doesn't exist.

    Tries a run-level exact match first (preserves that run's font/size/
    color exactly). Google Slides exports frequently split one visual line
    across several <a:r> runs with identical formatting though, so a target
    string spanning that split won't match at the run level — for those,
    falls back to paragraph-level replace: keeps the paragraph's first run
    (and its formatting) and clears the rest, which is a fine trade-off
    since the split runs share formatting in every case observed so far.

    Returns the set of replacement keys that were never found anywhere on
    the slide (a real "this text doesn't exist here" signal, as opposed to
    "found and handled")."""
    found = set()
    to_delete_paragraphs = []
    text_shapes = find_shapes_recursive(slide.shapes, lambda s: s.has_text_frame)

    for shape in text_shapes:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                for old, new in replacements.items():
                    if old in run.text:
                        found.add(old)
                        if new is None:
                            to_delete_paragraphs.append(para)
                        else:
                            run.text = run.text.replace(old, new)

    for shape in text_shapes:
        for para in shape.text_frame.paragraphs:
            if para in to_delete_paragraphs:
                continue
            full_text = "".join(r.text for r in para.runs)
            for old, new in replacements.items():
                if old in found:
                    continue
                if old in full_text and para.runs:
                    found.add(old)
                    if new is None:
                        to_delete_paragraphs.append(para)
                    else:
                        para.runs[0].text = full_text.replace(old, new)
                        for extra_run in para.runs[1:]:
                            extra_run.text = ""

    for para in to_delete_paragraphs:
        para._p.getparent().remove(para._p)

    return set(replacements.keys()) - found
