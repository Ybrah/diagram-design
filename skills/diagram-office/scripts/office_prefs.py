#!/usr/bin/env python3
"""Read or set how diagram-office picks a diagram's style for an Office target.

    office_prefs.py get [--project DIR]
    office_prefs.py set VALUE [--global | --project DIR]
    office_prefs.py clear [--global | --project DIR]

VALUE is one of:
    ask            ask the user every time (the default when nothing is stored)
    extract        always use the theme of the target .pptx/.docx
    default        always use diagram-design's own style
    profile:SLUG   always use the saved profile ~/.diagram-design/profiles/SLUG.md

Project preference: <project>/.diagram-office (wins). Global preference:
~/.diagram-design/office-preferences. Both files hold one line: `theme: VALUE`.
They are kept apart from diagram-design's `.diagram-design` marker, whose
grammar allows a single `profile:` line.
"""

from __future__ import annotations

import argparse
import json
import pathlib
import re
import sys

GLOBAL = pathlib.Path.home() / ".diagram-design" / "office-preferences"
PROJECT_NAME = ".diagram-office"
VALUE_RE = re.compile(r"ask|extract|default|profile:[a-z0-9][a-z0-9-]{0,63}")
LINE_RE = re.compile(r"[ \t]*theme:[ \t]*(\S+)[ \t]*\n?")


def _read(path: pathlib.Path) -> tuple[str | None, str | None]:
    """(value, problem). The file is untrusted data: accept only the exact grammar."""
    if not path.is_file():
        return None, None
    text = path.read_text(encoding="utf-8", errors="replace")
    match = LINE_RE.fullmatch(text)
    if not match or not VALUE_RE.fullmatch(match.group(1)):
        return None, f"{path} ignored: expected one line `theme: ask|extract|default|profile:<slug>`"
    value = match.group(1)
    if value.startswith("profile:") and value.split(":", 1)[1] == "default":
        value = "default"
    return value, None


def _project_root(start: pathlib.Path) -> pathlib.Path:
    start = start.resolve()
    for d in [start, *start.parents]:
        if (d / PROJECT_NAME).exists() or (d / ".git").exists():
            return d
    return start


def cmd_get(args) -> int:
    root = _project_root(args.project)
    problems = []
    for source, path in (("project", root / PROJECT_NAME), ("global", GLOBAL)):
        value, problem = _read(path)
        if problem:
            problems.append(problem)
        if value:
            result = {"theme": value, "source": source, "path": str(path)}
            break
    else:
        result = {"theme": "ask", "source": "built-in default", "path": None}
    if value and value.startswith("profile:"):
        slug = value.split(":", 1)[1]
        prof = pathlib.Path.home() / ".diagram-design" / "profiles" / f"{slug}.md"
        result["profile_exists"] = prof.is_file()
    if problems:
        result["warnings"] = problems
    print(json.dumps(result, indent=2))
    return 0


def _target(args) -> pathlib.Path:
    return GLOBAL if args.glob else _project_root(args.project) / PROJECT_NAME


def cmd_set(args) -> int:
    if not VALUE_RE.fullmatch(args.value):
        print("error: VALUE must be ask, extract, default or profile:<slug>", file=sys.stderr)
        return 2
    path = _target(args)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(f"theme: {args.value}\n", encoding="utf-8")
    print(f"saved theme: {args.value} → {path}")
    return 0


def cmd_clear(args) -> int:
    path = _target(args)
    if path.is_file():
        path.unlink()
        print(f"removed {path}")
    else:
        print(f"nothing stored at {path}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="cmd", required=True)
    for name, func in (("get", cmd_get), ("set", cmd_set), ("clear", cmd_clear)):
        p = sub.add_parser(name)
        if name == "set":
            p.add_argument("value")
        p.add_argument("--project", type=pathlib.Path, default=pathlib.Path.cwd())
        if name != "get":
            p.add_argument("--global", dest="glob", action="store_true")
        p.set_defaults(func=func)
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
