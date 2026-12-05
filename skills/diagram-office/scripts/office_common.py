"""Shared helpers for the diagram-office scripts.

Reads Office packages (.pptx/.potx/.docx/.dotx) as untrusted ZIP archives,
parses their theme, and provides the color math used to map an Office theme
onto diagram-design's semantic roles.
"""

from __future__ import annotations

import colorsys
import io
import os
import pathlib
import platform
import posixpath
import re
import subprocess
import zipfile
from dataclasses import dataclass, field

from defusedxml import ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
SLIDE_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
OFFICE_DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"

SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
         "accent4", "accent5", "accent6", "hlink", "folHlink"]

EMU_PER_INCH = 914400
TWIPS_PER_INCH = 1440

# Metric-compatible (or closest available) fallbacks, so a diagram rendered
# on a machine without the Office font keeps roughly the same text widths.
FONT_FALLBACKS = {
    "calibri": ["Carlito"],
    "calibri light": ["Carlito"],
    "cambria": ["Caladea"],
    "arial": ["Liberation Sans", "Arimo", "Helvetica"],
    "helvetica": ["Arial", "Liberation Sans"],
    "times new roman": ["Liberation Serif", "Tinos", "Times"],
    "courier new": ["Liberation Mono", "Cousine"],
    "aptos": ["Segoe UI", "Helvetica Neue"],
    "aptos display": ["Segoe UI", "Helvetica Neue"],
    "georgia": ["Gelasio"],
    "segoe ui": ["Selawik", "Helvetica Neue"],
}
SERIF_HINTS = ("cambria", "times", "georgia", "garamond", "serif", "palatino",
               "book", "century", "caladea", "baskerville", "minion")


class OfficeError(Exception):
    """A user-facing error about the input file."""


# --------------------------------------------------------------------------- package


@dataclass
class Package:
    path: pathlib.Path
    kind: str  # "pptx" or "docx"
    files: dict[str, bytes] = field(repr=False)

    def xml(self, name: str):
        data = self.files.get(name)
        if data is None:
            raise OfficeError(f"{self.path.name}: missing part {name}")
        return ET.fromstring(data)

    def rels(self, part: str) -> list[dict[str, str]]:
        directory, base = posixpath.split(part)
        rels_name = posixpath.join(directory, "_rels", base + ".rels")
        data = self.files.get(rels_name)
        if data is None:
            return []
        out = []
        for rel in ET.fromstring(data).findall("rel:Relationship", NS):
            target = rel.get("Target", "")
            if rel.get("TargetMode") != "External":
                target = posixpath.normpath(posixpath.join(directory, target)) if not target.startswith("/") else target.lstrip("/")
            out.append({"id": rel.get("Id", ""), "type": rel.get("Type", ""), "target": target})
        return out

    def rel_target(self, part: str, rel_type: str) -> str | None:
        for rel in self.rels(part):
            if rel["type"] == rel_type:
                return rel["target"]
        return None


MAX_PART_BYTES = 64 * 1024 * 1024


def open_package(path: str | os.PathLike) -> Package:
    path = pathlib.Path(path)
    suffix = path.suffix.lower()
    kinds = {".pptx": "pptx", ".potx": "pptx", ".pptm": "pptx",
             ".docx": "docx", ".dotx": "docx", ".docm": "docx"}
    if suffix not in kinds:
        raise OfficeError(f"{path.name}: expected .pptx, .potx, .docx or .dotx")
    if not path.is_file():
        raise OfficeError(f"{path}: file not found")
    try:
        with zipfile.ZipFile(path) as zf:
            files = {}
            for info in zf.infolist():
                if info.is_dir():
                    continue
                if info.file_size > MAX_PART_BYTES:
                    continue  # media we never read
                if info.filename.endswith((".xml", ".rels")):
                    files[info.filename] = zf.read(info)
    except zipfile.BadZipFile as exc:
        raise OfficeError(f"{path.name}: not a valid Office file ({exc})") from exc
    return Package(path, kinds[suffix], files)


def main_part(pkg: Package) -> str:
    target = pkg.rel_target("", OFFICE_DOC_REL)
    if target is None:
        # Root rels live at _rels/.rels; Package.rels("") resolves that path.
        raise OfficeError(f"{pkg.path.name}: no main document part")
    return target


# --------------------------------------------------------------------------- theme


@dataclass
class Theme:
    name: str
    colors: dict[str, str]  # slot -> "RRGGBB"
    major_font: str
    minor_font: str


def _color_value(el) -> str | None:
    for child in el:
        tag = child.tag.split("}")[1]
        if tag == "srgbClr":
            return child.get("val", "").upper()
        if tag == "sysClr":
            last = child.get("lastClr")
            if last:
                return last.upper()
            return {"windowText": "000000", "window": "FFFFFF"}.get(child.get("val", ""), None)
    return None


def theme_part(pkg: Package) -> str:
    main = main_part(pkg)
    if pkg.kind == "pptx":
        master = pkg.rel_target(main, SLIDE_MASTER_REL)
        if master is None:
            raise OfficeError(f"{pkg.path.name}: presentation has no slide master")
        theme = pkg.rel_target(master, THEME_REL)
    else:
        theme = pkg.rel_target(main, THEME_REL)
    if theme is None or theme not in pkg.files:
        raise OfficeError(f"{pkg.path.name}: no theme part found")
    return theme


def read_theme(pkg: Package) -> Theme:
    root = pkg.xml(theme_part(pkg))
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is None:
        raise OfficeError(f"{pkg.path.name}: theme has no color scheme")
    colors = {}
    for slot in SLOTS:
        el = scheme.find(f"a:{slot}", NS)
        value = _color_value(el) if el is not None else None
        if value and re.fullmatch(r"[0-9A-F]{6}", value):
            colors[slot] = value
    missing = [s for s in SLOTS[:5] if s not in colors]
    if missing:
        raise OfficeError(f"{pkg.path.name}: theme is missing colors {', '.join(missing)}")
    fonts = root.find(".//a:fontScheme", NS)

    def font(kind: str, default: str) -> str:
        el = fonts.find(f"a:{kind}/a:latin", NS) if fonts is not None else None
        face = (el.get("typeface") if el is not None else "") or default
        return face.strip() or default

    return Theme(
        name=root.get("name", "") or (scheme.get("name", "") or "Office theme"),
        colors=colors,
        major_font=font("majorFont", "Calibri Light"),
        minor_font=font("minorFont", "Calibri"),
    )


# --------------------------------------------------------------------------- color math


def rgb(hex6: str) -> tuple[float, float, float]:
    hex6 = hex6.lstrip("#")
    return tuple(int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))  # type: ignore[return-value]


def to_hex(c: tuple[float, float, float]) -> str:
    return "#" + "".join(f"{round(max(0, min(1, v)) * 255):02x}" for v in c)


def luminance(hex6: str) -> float:
    def lin(v: float) -> float:
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb(hex6)
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def contrast(a: str, b: str) -> float:
    la, lb = luminance(a), luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def mix(a: str, b: str, t: float) -> str:
    """Blend: t=0 gives a, t=1 gives b."""
    ca, cb = rgb(a), rgb(b)
    return to_hex(tuple(x + (y - x) * t for x, y in zip(ca, cb)))  # type: ignore[arg-type]


def is_dark(hex6: str) -> bool:
    return luminance(hex6) < 0.18


def saturation(hex6: str) -> float:
    _, l, s = colorsys.rgb_to_hls(*rgb(hex6))
    return s if 0.04 < l < 0.96 else 0.0


def ensure_contrast(color: str, bg: str, target: float) -> str:
    """Darken (on light bg) or lighten (on dark bg) until color clears target."""
    if contrast(color, bg) >= target:
        return to_hex(rgb(color))
    toward = "#000000" if not is_dark(bg) else "#ffffff"
    for step in range(1, 41):
        candidate = mix(color, toward, step * 0.025)
        if contrast(candidate, bg) >= target:
            return candidate
    return toward


def rgba(hex6: str, alpha: float) -> str:
    r, g, b = (round(v * 255) for v in rgb(hex6))
    return f"rgba({r},{g},{b},{alpha:g})"


def composite(hex6: str, alpha: float, bg: str) -> str:
    return mix(bg, hex6, alpha)


# --------------------------------------------------------------------------- fonts


def font_stack(face: str, generic: str) -> str:
    names = [face] + FONT_FALLBACKS.get(face.lower(), [])
    quoted = ", ".join(f"'{n}'" for n in names)
    return f"{quoted}, {generic}"


def generic_for(face: str) -> str:
    return "serif" if any(h in face.lower() for h in SERIF_HINTS) and "sans" not in face.lower() else "system-ui, sans-serif"


_FONT_CACHE: set[str] | None = None


def installed_fonts() -> set[str]:
    """Lower-cased family/file stems of locally installed fonts (best effort)."""
    global _FONT_CACHE
    if _FONT_CACHE is not None:
        return _FONT_CACHE
    names: set[str] = set()
    if platform.system() == "Linux":
        try:
            out = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=20).stdout
            for line in out.splitlines():
                for fam in line.split(","):
                    names.add(fam.strip().lower())
        except (OSError, subprocess.SubprocessError):
            pass
    dirs = [pathlib.Path("/System/Library/Fonts"), pathlib.Path("/Library/Fonts"),
            pathlib.Path.home() / "Library/Fonts",
            pathlib.Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts"),
            pathlib.Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
            pathlib.Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"]
    for d in dirs:
        if d.is_dir():
            for f in d.rglob("*"):
                if f.suffix.lower() in {".ttf", ".otf", ".ttc", ".dfont"}:
                    stem = re.sub(r"[-_ ]?(regular|bold|italic|light|medium|semibold|bd|it|i|b|z|l)$", "", f.stem.lower())
                    names.add(stem.replace("-", " ").replace("_", " "))
    _FONT_CACHE = names
    return names


def font_available(face: str) -> bool:
    face = face.lower()
    installed = installed_fonts()
    return face in installed or face.replace(" ", "") in {n.replace(" ", "") for n in installed}


# --------------------------------------------------------------------------- io


def read_bytes(path: pathlib.Path) -> io.BytesIO:
    return io.BytesIO(path.read_bytes())
