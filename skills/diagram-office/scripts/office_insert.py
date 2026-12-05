#!/usr/bin/env python3
"""Place a rendered diagram PNG into a PowerPoint deck or a Word document.

PowerPoint
    office_insert.py pptx --image d.png --out out.pptx [--into deck.pptx|template.potx]
        (--new-slide [--layout NAME|INDEX] [--title TEXT] [--position N] | --slide N)
        [--box X,Y,W,H] [--alt TEXT]

    New slide: the picture fills the layout's content placeholder (or the area
    under the title). Existing slide: it fills an empty content placeholder, or
    --box. The picture is scaled to fit, never cropped or stretched, and centred.

Word
    office_insert.py docx --image d.png --out out.docx [--into doc.docx|template.dotx]
        [--after-text TEXT | --replace-text TEXT | --at-end] [--width IN]
        [--max-height IN] [--caption TEXT] [--alt TEXT]

    Default width is the full text width of the last section.

Without --into a new file is created (16:9 deck / US Letter document).
"""

from __future__ import annotations

import argparse
import io
import pathlib
import sys
import zipfile

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from office_common import EMU_PER_INCH, OfficeError  # noqa: E402

TEMPLATE_TYPES = {
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
}
MARGIN = int(0.5 * EMU_PER_INCH)
GAP = int(0.2 * EMU_PER_INCH)


def _as_document_stream(path: pathlib.Path) -> io.BytesIO | pathlib.Path:
    """python-pptx/python-docx refuse template content types; present templates as documents."""
    if path.suffix.lower() not in {".potx", ".dotx"}:
        return path
    src = zipfile.ZipFile(path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                for old, new in TEMPLATE_TYPES.items():
                    text = text.replace(old, new)
                data = text.encode("utf-8")
            dst.writestr(info, data)
    buf.seek(0)
    return buf


def _image_size(path: pathlib.Path) -> tuple[int, int]:
    from PIL import Image
    with Image.open(path) as im:
        return im.size


def fit(box: tuple[int, int, int, int], img_w: int, img_h: int) -> tuple[int, int, int, int]:
    left, top, width, height = box
    scale = min(width / img_w, height / img_h)
    w, h = int(img_w * scale), int(img_h * scale)
    return left + (width - w) // 2, top + (height - h) // 2, w, h


# --------------------------------------------------------------------------- PowerPoint

CONTENT_TYPES = {"PICTURE", "OBJECT", "BODY", "CHART", "TABLE", "MEDIA_CLIP", "ORG_CHART", "BITMAP"}
TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
FOOTER_TYPES = {"FOOTER", "DATE", "SLIDE_NUMBER"}


def _ph_kind(ph) -> str:
    return str(ph.placeholder_format.type).split(".")[-1].split(" ")[0].upper()


def open_presentation(path: pathlib.Path | None):
    from pptx import Presentation
    if path is None:
        prs = Presentation()
        prs.slide_width, prs.slide_height = int(13.333 * EMU_PER_INCH), int(7.5 * EMU_PER_INCH)
        return prs
    return Presentation(_as_document_stream(path))


def content_box_for_layout(prs, layout_or_slide, *, placeholders=None):
    """(left, top, width, height) in EMU where a diagram fits on this layout, and why."""
    phs = list(placeholders if placeholders is not None else layout_or_slide.placeholders)
    content = [ph for ph in phs if _ph_kind(ph) in CONTENT_TYPES and ph.width and ph.height]
    if content:
        best = max(content, key=lambda ph: ph.width * ph.height)
        return (best.left, best.top, best.width, best.height), f"{_ph_kind(best).lower()} placeholder idx {best.placeholder_format.idx}"
    top = MARGIN
    titles = [ph for ph in phs if _ph_kind(ph) in TITLE_TYPES and ph.height is not None]
    if titles:
        top = max(ph.top + ph.height for ph in titles) + GAP
    bottom = prs.slide_height - MARGIN
    footers = [ph for ph in phs if _ph_kind(ph) in FOOTER_TYPES and ph.top is not None]
    if footers:
        bottom = min(bottom, min(ph.top for ph in footers) - GAP // 2)
    box = (MARGIN, top, prs.slide_width - 2 * MARGIN, max(bottom - top, int(EMU_PER_INCH)))
    return box, "area below the title" if titles else "slide minus 0.5in margins"


def _find_layout(prs, spec: str | None):
    layouts = list(prs.slide_layouts)
    if spec is None:
        for name in ("Title Only", "Title and Content"):
            for layout in layouts:
                if layout.name.lower() == name.lower():
                    return layout
        return layouts[min(5, len(layouts) - 1)]
    if spec.isdigit():
        index = int(spec)
        if not 0 <= index < len(layouts):
            raise OfficeError(f"layout index {index} out of range (0..{len(layouts) - 1})")
        return layouts[index]
    for layout in layouts:
        if layout.name.lower() == spec.lower():
            return layout
    raise OfficeError(f"no layout named {spec!r}; available: " + ", ".join(repr(l.name) for l in layouts))


def _empty_content_placeholders(slide):
    out = []
    for ph in slide.placeholders:
        if _ph_kind(ph) not in CONTENT_TYPES:
            continue
        if getattr(ph, "has_text_frame", False) and ph.text_frame.text.strip():
            continue
        if ph.element.tag.endswith("}pic") or ph.element.tag.endswith("}graphicFrame"):
            continue  # already filled
        out.append(ph)
    return out


def _parse_box(spec: str) -> tuple[int, int, int, int]:
    try:
        x, y, w, h = (float(v) for v in spec.split(","))
    except ValueError as exc:
        raise OfficeError("--box takes X,Y,W,H in inches, e.g. 0.5,1.4,12.3,5.6") from exc
    return tuple(int(v * EMU_PER_INCH) for v in (x, y, w, h))  # type: ignore[return-value]


def insert_pptx(args) -> int:
    prs = open_presentation(args.into)
    img_w, img_h = _image_size(args.image)
    if args.slide is not None:
        slides = list(prs.slides)
        if not 1 <= args.slide <= len(slides):
            raise OfficeError(f"--slide {args.slide} out of range (deck has {len(slides)} slides)")
        slide = slides[args.slide - 1]
    else:
        slide = prs.slides.add_slide(_find_layout(prs, args.layout))
        if args.position is not None:
            ids = prs.slides._sldIdLst  # noqa: SLF001 - python-pptx has no public reorder API
            new = list(ids)[-1]
            ids.remove(new)
            ids.insert(max(0, min(args.position - 1, len(ids))), new)
        if args.title is not None:
            if slide.shapes.title is None:
                raise OfficeError("this layout has no title placeholder; choose another --layout or drop --title")
            slide.shapes.title.text_frame.text = args.title

    empties = _empty_content_placeholders(slide)
    if args.box:
        box, why = _parse_box(args.box), "--box"
    elif empties:
        target = max(empties, key=lambda ph: ph.width * ph.height)
        box, why = (target.left, target.top, target.width, target.height), f"placeholder idx {target.placeholder_format.idx}"
    elif args.slide is None:
        box, why = content_box_for_layout(prs, slide)
    else:
        box, why = content_box_for_layout(prs, slide.slide_layout)
        others = [s.name for s in slide.shapes if not s.is_placeholder or _ph_kind(s) not in TITLE_TYPES]
        if others:
            print(f"warning: slide {args.slide} has no empty content placeholder; placed in the layout's "
                  f"content area, which may overlap: {', '.join(others)}. Pass --box to choose.", file=sys.stderr)
    # Remove every empty content placeholder so no "Click to add text" prompt shows behind the picture.
    for ph in empties:
        ph.element.getparent().remove(ph.element)

    left, top, width, height = fit(box, img_w, img_h)
    pic = slide.shapes.add_picture(str(args.image), left, top, width, height)
    pic.name = "Diagram"
    if args.alt:
        pic._element.nvPicPr.cNvPr.set("descr", args.alt)  # noqa: SLF001
    prs.save(args.out)
    index = list(prs.slides).index(slide) + 1
    print(f"wrote {args.out}: slide {index}, picture {width / EMU_PER_INCH:.2f}×{height / EMU_PER_INCH:.2f}in "
          f"at ({left / EMU_PER_INCH:.2f},{top / EMU_PER_INCH:.2f}) in {why}")
    return 0


# --------------------------------------------------------------------------- Word


def insert_docx(args) -> int:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.shared import Emu, Inches, Pt
    from docx.text.paragraph import Paragraph

    document = docx.Document(_as_document_stream(args.into)) if args.into else docx.Document()
    section = document.sections[-1]
    text_w = section.page_width - section.left_margin - section.right_margin
    text_h = section.page_height - section.top_margin - section.bottom_margin
    width = Inches(args.width) if args.width else text_w
    width = min(width, text_w)
    max_h = Inches(args.max_height) if args.max_height else int(text_h * 0.75)
    img_w, img_h = _image_size(args.image)
    height = int(width * img_h / img_w)
    if height > max_h:
        height = max_h
        width = int(height * img_w / img_h)

    def new_paragraph_after(par):
        p = OxmlElement("w:p")
        par._p.addnext(p)  # noqa: SLF001
        return Paragraph(p, par._parent)  # noqa: SLF001

    paragraphs = document.paragraphs
    if args.replace_text:
        matches = [p for p in paragraphs if args.replace_text in p.text]
        if not matches:
            raise OfficeError(f"no paragraph contains {args.replace_text!r}")
        target = matches[0]
        for run in list(target.runs):
            run._r.getparent().remove(run._r)  # noqa: SLF001
        holder = target
    elif args.after_text:
        matches = [p for p in paragraphs if args.after_text in p.text]
        if not matches:
            raise OfficeError(f"no paragraph contains {args.after_text!r}")
        holder = new_paragraph_after(matches[0])
    else:
        holder = document.add_paragraph()
    holder.alignment = WD_ALIGN_PARAGRAPH.CENTER
    holder.paragraph_format.keep_with_next = bool(args.caption)
    run = holder.add_run()
    run.add_picture(str(args.image), width=Emu(width), height=Emu(height))
    if args.alt:
        for doc_pr in run._r.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):  # noqa: SLF001
            doc_pr.set("descr", args.alt)
    if args.caption:
        cap = new_paragraph_after(holder)
        if "Caption" in [s.name for s in document.styles]:
            cap.style = document.styles["Caption"]
            cap.add_run(args.caption)
        else:
            r = cap.add_run(args.caption)
            r.italic = True
            r.font.size = Pt(9)
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.save(args.out)
    print(f"wrote {args.out}: picture {width / EMU_PER_INCH:.2f}×{height / EMU_PER_INCH:.2f}in "
          f"(text width {text_w / EMU_PER_INCH:.2f}in)")
    return 0


# --------------------------------------------------------------------------- cli


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("pptx")
    p.add_argument("--image", type=pathlib.Path, required=True)
    p.add_argument("--out", type=pathlib.Path, required=True)
    p.add_argument("--into", type=pathlib.Path)
    where = p.add_mutually_exclusive_group()
    where.add_argument("--slide", type=int, help="existing slide number (1-based)")
    where.add_argument("--new-slide", action="store_true", help="add a slide (default)")
    p.add_argument("--layout", help="layout name or index for a new slide")
    p.add_argument("--title")
    p.add_argument("--position", type=int, help="1-based position of the new slide (default: last)")
    p.add_argument("--box", help="X,Y,W,H in inches")
    p.add_argument("--alt")
    p.set_defaults(func=insert_pptx)

    d = sub.add_parser("docx")
    d.add_argument("--image", type=pathlib.Path, required=True)
    d.add_argument("--out", type=pathlib.Path, required=True)
    d.add_argument("--into", type=pathlib.Path)
    where = d.add_mutually_exclusive_group()
    where.add_argument("--after-text")
    where.add_argument("--replace-text")
    where.add_argument("--at-end", action="store_true")
    d.add_argument("--width", type=float, help="inches (default: text width)")
    d.add_argument("--max-height", type=float, help="inches (default: 75%% of text height)")
    d.add_argument("--caption")
    d.add_argument("--alt")
    d.set_defaults(func=insert_docx)

    args = parser.parse_args(argv)
    if not args.image.is_file():
        print(f"error: {args.image} not found", file=sys.stderr)
        return 2
    if args.into is not None and args.into.resolve() == args.out.resolve():
        print("error: --out must differ from --into (the original is never overwritten)", file=sys.stderr)
        return 2
    try:
        return args.func(args)
    except OfficeError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
