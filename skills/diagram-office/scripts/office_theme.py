#!/usr/bin/env python3
"""Inspect an Office file and (optionally) turn its theme into a diagram-design profile.

    office_theme.py inspect <file> [--json]
        Theme colors and fonts, background, slide/page geometry, the boxes a
        diagram can be placed in, and the viewBox that keeps labels readable there.

    office_theme.py profile <file> [--slug SLUG] [--name NAME] [--print] [--force]
        Map the theme onto diagram-design's semantic roles, check contrast, and
        write ~/.diagram-design/profiles/<slug>.md (a full style-guide snapshot).

Only run `profile` after the user chose "use the file's theme" (see SKILL.md):
the theme is never adopted silently.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import pathlib
import re
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from office_common import (  # noqa: E402
    EMU_PER_INCH, NS, TWIPS_PER_INCH, OfficeError, Package, composite, contrast,
    ensure_contrast, font_available, font_stack, generic_for, is_dark, main_part,
    mix, open_package, read_theme, rgba, saturation, SLIDE_MASTER_REL, Theme,
)

SKILL_DIR = pathlib.Path(__file__).resolve().parents[1]
STYLE_GUIDE = SKILL_DIR.parent / "diagram-design" / "references" / "style-guide.md"
PROFILE_DIR = pathlib.Path.home() / ".diagram-design" / "profiles"
SLUG_RE = re.compile(r"[a-z0-9][a-z0-9-]{0,63}")

# Smallest rendered sizes (points) we accept once the picture is scaled into place.
MIN_PT = {
    "slide": {"node-name": 12.0, "sublabel": 9.0},
    "doc": {"node-name": 9.0, "sublabel": 7.0},
}
# Type ramp (px in viewBox units) from diagram-design output-spec.md.
RAMP = {"slide": ("presentation", {"node-name": 16, "sublabel": 12}),
        "doc": ("standard", {"node-name": 12, "sublabel": 9})}

SCHEME_TO_SLOT = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
                  "lt1": "lt1", "dk1": "dk1", "lt2": "lt2", "dk2": "dk2"}


# --------------------------------------------------------------------------- geometry


def _round4(v: float) -> int:
    return max(4, int(v // 4 * 4))


def readable_viewbox(box_w_in: float, box_h_in: float, medium: str) -> dict:
    """Largest viewBox width whose ramp still prints at MIN_PT once scaled to the box."""
    box_w_pt = box_w_in * 72
    ramp_name, ramp = RAMP[medium]
    max_w = min(box_w_pt * ramp[role] / MIN_PT[medium][role] for role in ramp)
    width = _round4(min(max(max_w, 480), 1280))
    height = _round4(width * box_h_in / box_w_in)
    pt_per_unit = box_w_pt / width
    return {
        "viewBox": f"0 0 {width} {height}",
        "type_ramp": ramp_name,
        "pt_per_unit": round(pt_per_unit, 3),
        "rendered_pt": {role: round(px * pt_per_unit, 1) for role, px in ramp.items()},
        "note": "Height is the most the box holds; a shorter diagram is fine (it is centered).",
    }


def _box(left, top, width, height) -> dict:
    return {"x": round(left / EMU_PER_INCH, 3), "y": round(top / EMU_PER_INCH, 3),
            "w": round(width / EMU_PER_INCH, 3), "h": round(height / EMU_PER_INCH, 3)}


MARGIN_IN = 0.5


def pptx_layouts(path: pathlib.Path) -> tuple[dict, list[dict]]:
    from office_insert import open_presentation, content_box_for_layout  # local import: python-pptx
    prs = open_presentation(path)
    size = {"w": round(prs.slide_width / EMU_PER_INCH, 3), "h": round(prs.slide_height / EMU_PER_INCH, 3)}
    layouts = []
    for i, layout in enumerate(prs.slide_layouts):
        box, source = content_box_for_layout(prs, layout)
        layouts.append({
            "index": i,
            "name": layout.name,
            "has_title": any(ph.placeholder_format.type is not None and "TITLE" in str(ph.placeholder_format.type)
                             for ph in layout.placeholders),
            "diagram_box_in": _box(*box),
            "box_from": source,
            "recommended": readable_viewbox(box[2] / EMU_PER_INCH, box[3] / EMU_PER_INCH, "slide"),
        })
    return size, layouts


def docx_geometry(pkg: Package) -> dict:
    root = pkg.xml(main_part(pkg))
    sect = root.findall(".//w:body/w:sectPr", NS) or root.findall(".//w:sectPr", NS)
    w_ns = NS["w"]

    def attr(el, name, default):
        if el is None:
            return default
        value = el.get(f"{{{w_ns}}}{name}")
        try:
            return int(float(value)) if value is not None else default
        except ValueError:
            return default

    sp = sect[-1] if sect else None
    pg = sp.find("w:pgSz", NS) if sp is not None else None
    mar = sp.find("w:pgMar", NS) if sp is not None else None
    width, height = attr(pg, "w", 11906), attr(pg, "h", 16838)  # A4 default
    left, right = attr(mar, "left", 1440), attr(mar, "right", 1440)
    top, bottom = attr(mar, "top", 1440), attr(mar, "bottom", 1440)
    cw = (width - left - right) / TWIPS_PER_INCH
    ch = (height - top - bottom) / TWIPS_PER_INCH
    # Default diagram box: full text width, at most 60% of the text height.
    box_h = min(ch * 0.6, cw * 0.625)
    return {
        "page_in": {"w": round(width / TWIPS_PER_INCH, 3), "h": round(height / TWIPS_PER_INCH, 3)},
        "content_in": {"w": round(cw, 3), "h": round(ch, 3)},
        "diagram_box_in": {"w": round(cw, 3), "h": round(box_h, 3)},
        "recommended": readable_viewbox(cw, box_h, "doc"),
    }


# --------------------------------------------------------------------------- background


def pptx_background(pkg: Package, theme: Theme) -> tuple[str, str]:
    """Resolve the slide master's solid background, else bg1. Returns (hex, how)."""
    master = pkg.rel_target(main_part(pkg), SLIDE_MASTER_REL)
    root = pkg.xml(master)
    clr_map = root.find("p:clrMap", NS)
    mapping = dict(clr_map.attrib) if clr_map is not None else {}

    def scheme(val: str) -> str | None:
        slot = mapping.get(val, val)
        slot = SCHEME_TO_SLOT.get(slot, slot)
        return theme.colors.get(slot)

    bg = root.find("p:cSld/p:bg", NS)
    if bg is not None:
        for fill in bg.iter(f"{{{NS['a']}}}srgbClr"):
            return fill.get("val", "FFFFFF").upper(), "slide master background (solid)"
        for fill in bg.iter(f"{{{NS['a']}}}schemeClr"):
            value = scheme(fill.get("val", "bg1"))
            if value:
                return value, f"slide master background ({fill.get('val')})"
        if bg.find(".//a:gradFill", NS) is not None or bg.find(".//a:blipFill", NS) is not None:
            return scheme("bg1") or "FFFFFF", "gradient/picture background; approximated by bg1"
    return scheme("bg1") or "FFFFFF", "bg1 (no explicit master background)"


def docx_background(pkg: Package) -> tuple[str, str]:
    root = pkg.xml(main_part(pkg))
    bg = root.find("w:background", NS)
    if bg is not None:
        color = bg.get(f"{{{NS['w']}}}color", "")
        if re.fullmatch(r"[0-9A-Fa-f]{6}", color):
            return color.upper(), "document page color"
    return "FFFFFF", "white page (Word default)"


# --------------------------------------------------------------------------- mapping


def _skin(theme: Theme, paper: str, dark: bool) -> tuple[dict, dict]:
    c = {k: "#" + v.lower() for k, v in theme.colors.items()}
    paper = "#" + paper.lstrip("#").lower()
    if dark:
        ink_base, muted_base = c["lt1"], c.get("lt2", c["lt1"])
    else:
        ink_base, muted_base = c["dk1"], c.get("dk2", c["dk1"])
    ink = ensure_contrast(ink_base, paper, 7.0)
    muted = muted_base
    if contrast(muted, paper) < 4.5 or contrast(muted, ink) < 1.25:
        muted = mix(ink, paper, 0.35)
    muted = ensure_contrast(muted, paper, 4.5)
    soft = ensure_contrast(mix(muted, paper, 0.18), paper, 4.5)

    accents = [k for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6") if k in c]
    focal = "accent1"
    if saturation(c["accent1"]) < 0.15:  # a grey accent1 makes a weak focal color
        focal = max(accents, key=lambda k: saturation(c[k]))
    accent = ensure_contrast(c[focal], paper, 4.5)
    link = ensure_contrast(c.get("hlink", c.get("accent2", accent)), paper, 4.5)
    tint_alpha = 0.10 if dark else 0.08
    fill = composite(accent, 0.85, paper)
    ink_strong = "#111111" if contrast("#111111", fill) >= contrast("#ffffff", fill) else "#ffffff"
    series = [ensure_contrast(c[k], paper, 3.0) for k in accents if k != focal][:5]
    while len(series) < 5:
        series.append(mix(muted, paper, 0.1 * len(series)))

    roles = {
        "paper": paper,
        "paper-2": mix(paper, ink, 0.06),
        "ink": ink,
        "ink-strong": ink_strong,
        "muted": muted,
        "soft": soft,
        "rule": rgba(ink, 0.12),
        "rule-solid": mix(paper, ink, 0.25),
        "accent": accent,
        "accent-tint": rgba(accent, tint_alpha),
        "link": link,
    }
    for i, value in enumerate(series, start=1):
        roles[f"series-{i}"] = value
    report = {
        "ink": round(contrast(ink, paper), 2),
        "muted": round(contrast(muted, paper), 2),
        "soft": round(contrast(soft, paper), 2),
        "accent": round(contrast(accent, paper), 2),
        "link": round(contrast(link, paper), 2),
        "ink-strong on accent fill": round(contrast(ink_strong, fill), 2),
        "accent from": focal + ("" if accent == c[focal] else " (adjusted for 4.5:1)"),
    }
    return roles, report


def build_mapping(pkg: Package) -> dict:
    theme = read_theme(pkg)
    if pkg.kind == "pptx":
        bg, how = pptx_background(pkg, theme)
    else:
        bg, how = docx_background(pkg)
    target_dark = is_dark(bg)
    # The skin matching the target's background uses that background as paper;
    # the other skin is derived from the theme's opposite base color.
    if target_dark:
        dark_paper, light_paper = bg, theme.colors["lt1"]
    else:
        light_paper = bg
        dark_paper = theme.colors["dk2"] if is_dark(theme.colors.get("dk2", "000000")) else theme.colors["dk1"]
    light, light_report = _skin(theme, light_paper, dark=False)
    dark, dark_report = _skin(theme, dark_paper, dark=True)
    return {
        "theme": theme,
        "background": {"hex": "#" + bg.lower(), "source": how, "dark": target_dark},
        "recommended_skin": "dark" if target_dark else "light",
        "light": light, "dark": dark,
        "contrast": {"light": light_report, "dark": dark_report},
    }


# --------------------------------------------------------------------------- profile


def _replace_row(text: str, key: str, cols: dict[int, str]) -> str:
    pattern = re.compile(rf"^\| `{re.escape(key)}` \|.*$", re.M)
    match = pattern.search(text)
    if not match:
        raise OfficeError(f"style guide has no `{key}` row; is diagram-design up to date?")
    cells = match.group(0).split("|")
    for index, value in cols.items():
        cells[index] = f" {value} "
    return text[:match.start()] + "|".join(cells) + text[match.end():]


def render_profile(mapping: dict, slug: str, name: str, source_name: str) -> str:
    theme: Theme = mapping["theme"]
    text = STYLE_GUIDE.read_text(encoding="utf-8")
    text = re.sub(r"\A<!-- diagram-design-profile.*?-->\n\n?", "", text, flags=re.S)
    light, dark = mapping["light"], mapping["dark"]
    for role in ("paper", "paper-2", "ink", "ink-strong", "muted", "soft", "rule",
                 "rule-solid", "accent", "accent-tint", "link"):
        text = _replace_row(text, role, {3: f"`{light[role]}`", 4: f"`{dark[role]}`"})
    for i in range(1, 6):
        text = _replace_row(text, f"series-{i}", {2: f"`{light[f'series-{i}']}`", 3: f"`{dark[f'series-{i}']}`"})

    head, body = theme.major_font, theme.minor_font
    text = _replace_row(text, "title", {2: head})
    text = _replace_row(text, "callout", {2: f"{head} *italic*" if generic_for(head) == "serif" else head})
    text = _replace_row(text, "node-name", {2: f"{body} (sans)"})
    text = re.sub(r"^Font source: `web`$", "Font source: `system`", text, flags=re.M)

    note = (
        f"> **Brand palette source:** Office theme “{theme.name}” from `{source_name}`. "
        f"`ink`/`muted` come from dk1/dk2 (lt1/lt2 on dark), `accent` from "
        f"{mapping['contrast']['light']['accent from']}, `link` from hlink, `series-1..5` from the "
        f"remaining accents. Values were darkened or lightened only where needed to meet the contrast "
        f"contract below. Target background: {mapping['background']['hex']} "
        f"({mapping['background']['source']}); use the **{mapping['recommended_skin']}** skin.\n>\n"
        f"> **Office font stacks** (use these in the diagram's CSS; Font source is `system`): "
        f"heading/title `{font_stack(head, generic_for(head))}`; "
        f"body/node-name `{font_stack(body, generic_for(body))}`; mono roles keep "
        f"`'Geist Mono', ui-monospace, monospace`."
    )
    text = re.sub(r"^> \*\*Brand palette source:\*\*.*$", lambda _m: note, text, count=1, flags=re.M)
    lr, dr = mapping["contrast"]["light"], mapping["contrast"]["dark"]
    current = (f"- **Current values:** light `accent` {lr['accent']}:1, `soft` {lr['soft']}:1, "
               f"`link` {lr['link']}:1, `muted` {lr['muted']}:1 on `{light['paper']}`; dark `accent` "
               f"{dr['accent']}:1, `soft` {dr['soft']}:1, `link` {dr['link']}:1 on `{dark['paper']}`.")
    text = re.sub(r"^- \*\*Current defaults:\*\*.*$", lambda _m: current, text, count=1, flags=re.M)

    today = dt.date.today().isoformat()
    clean = lambda s: re.sub(r"\s+", " ", s).replace("--", "-").strip() or "none"  # noqa: E731
    header = (
        "<!-- diagram-design-profile\n"
        f"name: {clean(name)}\nslug: {slug}\nsource-url: none\n"
        f"created: {today}\nupdated: {today}\n"
        f"notes: {clean(f'Extracted from Office theme {theme.name} in {source_name}; recommended skin {mapping['recommended_skin']}')}\n"
        "-->\n"
    )
    return header + text


def default_slug(path: pathlib.Path) -> str:
    stem = re.sub(r"[^a-z0-9]+", "-", path.stem.lower()).strip("-") or "theme"
    return ("office-" + stem)[:64].rstrip("-")


# --------------------------------------------------------------------------- commands


def cmd_inspect(args) -> int:
    pkg = open_package(args.file)
    mapping = build_mapping(pkg)
    theme: Theme = mapping["theme"]
    info: dict = {
        "file": str(pkg.path), "kind": pkg.kind, "theme": theme.name,
        "colors": {k: "#" + v.lower() for k, v in theme.colors.items()},
        "fonts": {
            "heading": theme.major_font, "body": theme.minor_font,
            "installed_here": {theme.major_font: font_available(theme.major_font),
                               theme.minor_font: font_available(theme.minor_font)},
        },
        "background": mapping["background"],
        "recommended_skin": mapping["recommended_skin"],
    }
    if pkg.kind == "pptx":
        size, layouts = pptx_layouts(pkg.path)
        info["slide_in"] = size
        info["layouts"] = layouts
    else:
        info["page"] = docx_geometry(pkg)
    if args.json:
        print(json.dumps(info, indent=2))
        return 0
    print(f"{pkg.path.name} ({pkg.kind}) — theme “{theme.name}”")
    print("  colors: " + "  ".join(f"{k}={v}" for k, v in info["colors"].items()))
    for role, face in (("heading", theme.major_font), ("body", theme.minor_font)):
        flag = "" if font_available(face) else "  (not installed here: the picture will use a fallback)"
        print(f"  {role} font: {face}{flag}")
    print(f"  background: {mapping['background']['hex']} — {mapping['background']['source']}"
          f" → {mapping['recommended_skin']} skin")
    if pkg.kind == "pptx":
        print(f"  slide: {info['slide_in']['w']}in × {info['slide_in']['h']}in")
        for lay in info["layouts"]:
            b, rec = lay["diagram_box_in"], lay["recommended"]
            print(f"  layout {lay['index']:>2} “{lay['name']}”: box {b['w']}×{b['h']}in at ({b['x']},{b['y']}) "
                  f"[{lay['box_from']}] → viewBox {rec['viewBox']} ({rec['type_ramp']} ramp)")
    else:
        pg = info["page"]
        rec = pg["recommended"]
        print(f"  page: {pg['page_in']['w']}×{pg['page_in']['h']}in, text area {pg['content_in']['w']}×{pg['content_in']['h']}in")
        print(f"  diagram box: {pg['diagram_box_in']['w']}×{pg['diagram_box_in']['h']}in → viewBox {rec['viewBox']} "
              f"({rec['type_ramp']} ramp; node-name prints at {rec['rendered_pt']['node-name']}pt)")
    return 0


def cmd_profile(args) -> int:
    pkg = open_package(args.file)
    slug = args.slug or default_slug(pkg.path)
    if not SLUG_RE.fullmatch(slug) or slug == "default":
        raise OfficeError(f"invalid profile slug {slug!r} (lowercase letters, digits, hyphens; not 'default')")
    mapping = build_mapping(pkg)
    name = args.name or f"{pkg.path.stem} (Office theme)"
    body = render_profile(mapping, slug, name, pkg.path.name)
    summary = {
        "slug": slug,
        "recommended_skin": mapping["recommended_skin"],
        "background": mapping["background"],
        "light": mapping["light"], "dark": mapping["dark"],
        "contrast": mapping["contrast"],
        "fonts": {"heading": mapping["theme"].major_font, "body": mapping["theme"].minor_font},
    }
    if args.print:
        sys.stdout.write(body)
        return 0
    dest = PROFILE_DIR / f"{slug}.md"
    if dest.exists() and not args.force:
        raise OfficeError(f"{dest} exists; pass --force to replace it (or choose another --slug)")
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    dest.write_text(body, encoding="utf-8")
    summary["profile_path"] = str(dest)
    print(json.dumps(summary, indent=2))
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("inspect", help="report theme, background and placement geometry")
    p.add_argument("file", type=pathlib.Path)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_inspect)
    p = sub.add_parser("profile", help="write a diagram-design profile from the theme")
    p.add_argument("file", type=pathlib.Path)
    p.add_argument("--slug")
    p.add_argument("--name")
    p.add_argument("--print", action="store_true", help="print the profile instead of saving it")
    p.add_argument("--force", action="store_true", help="replace an existing profile with this slug")
    p.set_defaults(func=cmd_profile)
    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except OfficeError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
