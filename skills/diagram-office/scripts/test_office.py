#!/usr/bin/env python3
"""Smoke test for the diagram-office scripts. Builds themed fixtures in a temp dir.

    python3 skills/diagram-office/scripts/test_office.py
"""

from __future__ import annotations

import io
import json
import os
import pathlib
import re
import subprocess
import sys
import tempfile
import zipfile

HERE = pathlib.Path(__file__).resolve().parent
SCHEME = {"dk1": "1B1F3B", "lt1": "FFFFFF", "dk2": "2E4057", "lt2": "E8EEF2", "accent1": "0F9D8A",
          "accent2": "F2A541", "accent3": "D1495B", "accent4": "5C6BC0", "accent5": "8E7DBE",
          "accent6": "66A182", "hlink": "1565C0", "folHlink": "6A1B9A"}


def retheme(data: bytes, theme_re: str, dark_bg: bool = False, template: bool = False) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for info in src.infolist():
            d = src.read(info)
            if re.fullmatch(theme_re, info.filename):
                t = d.decode()
                for k, v in SCHEME.items():
                    t = re.sub(rf"(<a:{k}>)(.*?)(</a:{k}>)", rf'\1<a:srgbClr val="{v}"/>\3', t, flags=re.S)
                t = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', r"\1Georgia", t)
                t = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', r"\1Arial", t)
                d = t.encode()
            if dark_bg and info.filename == "ppt/slideMasters/slideMaster1.xml":
                t = re.sub(r"<p:bg>.*?</p:bg>", "", d.decode(), flags=re.S)
                t = t.replace("<p:cSld>", '<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="tx2"/>'
                              "</a:solidFill><a:effectLst/></p:bgPr></p:bg>", 1)
                d = t.encode()
            if template and info.filename == "[Content_Types].xml":
                d = d.replace(b"presentation.main+xml", b"template.main+xml")
            z.writestr(info, d)
    return buf.getvalue()


def run(*args: str, env=None) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, *args], capture_output=True, text=True, env=env)


def check(cond: bool, msg: str) -> None:
    if not cond:
        raise SystemExit(f"FAIL: {msg}")
    print(f"OK: {msg}")


def main() -> int:
    import docx
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Inches

    with tempfile.TemporaryDirectory() as tmp:
        t = pathlib.Path(tmp)
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        prs.slides.add_slide(prs.slide_layouts[1]).shapes.title.text = "Agenda"
        b = io.BytesIO()
        prs.save(b)
        (t / "light.pptx").write_bytes(retheme(b.getvalue(), r"ppt/theme/theme\d+\.xml"))
        (t / "dark.pptx").write_bytes(retheme(b.getvalue(), r"ppt/theme/theme\d+\.xml", dark_bg=True))
        (t / "tpl.potx").write_bytes(retheme(b.getvalue(), r"ppt/theme/theme\d+\.xml", template=True))
        d = docx.Document()
        d.add_paragraph("Intro.")
        d.add_paragraph("{{diagram}}")
        b = io.BytesIO()
        d.save(b)
        (t / "doc.docx").write_bytes(retheme(b.getvalue(), r"word/theme/theme1\.xml"))
        Image.new("RGB", (1200, 500), "white").save(t / "d.png")

        theme = HERE / "office_theme.py"
        insert = HERE / "office_insert.py"
        prefs = HERE / "office_prefs.py"

        r = run(str(theme), "inspect", str(t / "light.pptx"), "--json")
        info = json.loads(r.stdout)
        check(info["colors"]["accent1"] == "#0f9d8a" and info["fonts"]["body"] == "Arial", "pptx theme colors and fonts")
        check(info["recommended_skin"] == "light", "light deck → light skin")
        r = run(str(theme), "inspect", str(t / "dark.pptx"), "--json")
        check(json.loads(r.stdout)["background"]["hex"] == "#2e4057", "dark master background resolved via clrMap")
        r = run(str(theme), "inspect", str(t / "tpl.potx"), "--json")
        check(r.returncode == 0, ".potx inspect")
        r = run(str(theme), "inspect", str(t / "doc.docx"), "--json")
        page = json.loads(r.stdout)["page"]
        check(page["recommended"]["rendered_pt"]["sublabel"] >= 7.0, "docx viewBox keeps sublabels ≥ 7pt")

        env = dict(os.environ, HOME=str(t / "home"))
        r = run(str(theme), "profile", str(t / "light.pptx"), env=env)
        check(r.returncode == 0, "profile written")
        summary = json.loads(r.stdout)
        body = pathlib.Path(summary["profile_path"]).read_text()
        check(body.startswith("<!-- diagram-design-profile") and "Font source: `system`" in body, "profile header + system fonts")
        check(summary["contrast"]["light"]["accent"] >= 4.5, "accent meets 4.5:1")
        r = run(str(theme), "profile", str(t / "light.pptx"), env=env)
        check(r.returncode == 2, "existing profile not overwritten without --force")
        repo = HERE.parents[2]
        vc = repo / "scripts" / "verify-contrast.py"
        if vc.is_file():
            r = run(str(vc), "--style-guide", summary["profile_path"], "--quiet")
            check(r.returncode == 0, "profile passes diagram-design verify-contrast")

        r = run(str(prefs), "get", "--project", str(t), env=env)
        check(json.loads(r.stdout)["theme"] == "ask", "preference defaults to ask")
        run(str(prefs), "set", "extract", "--project", str(t), env=env)
        check(json.loads(run(str(prefs), "get", "--project", str(t), env=env).stdout)["theme"] == "extract", "project preference stored")
        (t / ".diagram-office").write_text("theme: rm -rf /\n")
        got = json.loads(run(str(prefs), "get", "--project", str(t), env=env).stdout)
        check(got["theme"] == "ask" and got.get("warnings"), "malformed preference ignored")

        r = run(str(insert), "pptx", "--into", str(t / "light.pptx"), "--out", str(t / "o.pptx"),
                "--image", str(t / "d.png"), "--new-slide", "--layout", "Title Only", "--title", "T",
                "--position", "1", "--alt", "alt")
        check(r.returncode == 0, "pptx insert on new slide")
        out = Presentation(str(t / "o.pptx"))
        pics = [s for s in out.slides[0].shapes if s.shape_type == 13]
        check(len(out.slides) == 2 and len(pics) == 1, "new slide placed first with one picture")
        check(pics[0]._element.nvPicPr.cNvPr.get("descr") == "alt", "alt text set")
        r = run(str(insert), "pptx", "--into", str(t / "light.pptx"), "--out", str(t / "o2.pptx"),
                "--image", str(t / "d.png"), "--slide", "1")
        out = Presentation(str(t / "o2.pptx"))
        kinds = [str(p.placeholder_format.type) for p in out.slides[0].placeholders]
        pics = [s for s in out.slides[0].shapes if s.shape_type == 13]
        check(r.returncode == 0 and not any("OBJECT" in k or "BODY" in k for k in kinds) and len(pics) == 1,
              "existing slide: empty content placeholder replaced by the picture")
        r = run(str(insert), "pptx", "--into", str(t / "tpl.potx"), "--out", str(t / "o3.pptx"), "--image", str(t / "d.png"))
        check(r.returncode == 0, "insert from .potx")
        r = run(str(insert), "pptx", "--into", str(t / "light.pptx"), "--out", str(t / "light.pptx"), "--image", str(t / "d.png"))
        check(r.returncode == 2, "refuses to overwrite the input")

        r = run(str(insert), "docx", "--into", str(t / "doc.docx"), "--out", str(t / "o.docx"), "--image",
                str(t / "d.png"), "--replace-text", "{{diagram}}", "--caption", "Figure 1", "--alt", "alt")
        check(r.returncode == 0, "docx insert")
        doc = docx.Document(str(t / "o.docx"))
        texts = [p.text for p in doc.paragraphs]
        check("{{diagram}}" not in texts and "Figure 1" in texts and len(doc.inline_shapes) == 1, "docx placeholder replaced + caption")
    print("All diagram-office tests passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
