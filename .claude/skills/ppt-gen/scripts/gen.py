#!/usr/bin/env python3
"""Markdown / docx -> .pptx generator for ppt-gen skill.

Input format (structured markdown):
    # Cover Title
    > Subtitle / Speaker / Date

    ## Slide 1 Title
    - bullet 1
    - bullet 2
      - sub bullet

    ## Slide 2 Title
    Plain paragraph as body.

Usage:
    python gen.py --input in.md --output out.pptx [--template master.pptx]
"""

from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional


@dataclass
class Bullet:
    text: str
    level: int = 0


@dataclass
class Slide:
    title: str
    bullets: list[Bullet] = field(default_factory=list)
    paragraphs: list[str] = field(default_factory=list)


@dataclass
class Deck:
    cover_title: str = ""
    cover_subtitle: str = ""
    slides: list[Slide] = field(default_factory=list)


def parse_markdown(text: str) -> Deck:
    """Parse structured markdown into a Deck."""
    deck = Deck()
    current: Optional[Slide] = None
    in_cover = True

    for raw in text.splitlines():
        line = raw.rstrip()
        if not line.strip():
            continue

        if line.startswith("# ") and in_cover:
            deck.cover_title = line[2:].strip()
        elif line.startswith("> ") and in_cover:
            sub = line[2:].strip()
            deck.cover_subtitle = (
                f"{deck.cover_subtitle}\n{sub}" if deck.cover_subtitle else sub
            )
        elif line.startswith("## "):
            in_cover = False
            if current is not None:
                deck.slides.append(current)
            current = Slide(title=line[3:].strip())
        elif current is not None:
            indent = len(raw) - len(raw.lstrip(" "))
            stripped = raw.strip()
            if stripped.startswith("- "):
                level = indent // 2
                current.bullets.append(Bullet(text=stripped[2:].strip(), level=level))
            elif stripped.startswith("### "):
                current.bullets.append(Bullet(text=stripped[4:].strip(), level=0))
            else:
                current.paragraphs.append(stripped)

    if current is not None:
        deck.slides.append(current)

    return deck


def parse_docx_to_markdown(path: Path) -> str:
    """Read a .docx file and emit markdown-ish text."""
    from docx import Document

    doc = Document(str(path))
    out: list[str] = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style = para.style.name if para.style else ""
        if "Title" in style or "Heading 1" in style:
            out.append(f"# {text}")
        elif "Heading 2" in style:
            out.append(f"## {text}")
        elif "Heading 3" in style:
            out.append(f"### {text}")
        elif "List" in style:
            out.append(f"- {text}")
        else:
            out.append(text)
    return "\n".join(out)


def render_deck(deck: Deck, output: Path, template: Optional[Path] = None) -> int:
    """Render a Deck to .pptx; return number of slides written."""
    from pptx import Presentation
    from pptx.util import Pt

    prs = (
        Presentation(str(template))
        if template is not None and template.exists()
        else Presentation()
    )

    cover_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(cover_layout)
    if slide.shapes.title is not None:
        slide.shapes.title.text = deck.cover_title or "Untitled"
    if len(slide.placeholders) > 1 and deck.cover_subtitle:
        slide.placeholders[1].text = deck.cover_subtitle

    content_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else cover_layout

    for s in deck.slides:
        cs = prs.slides.add_slide(content_layout)
        if cs.shapes.title is not None:
            cs.shapes.title.text = s.title

        body = next(
            (ph for ph in cs.placeholders if ph.placeholder_format.idx != 0),
            None,
        )
        if body is None:
            continue

        tf = body.text_frame
        tf.clear()
        items: list[tuple[str, int]] = [(b.text, b.level) for b in s.bullets]
        items.extend((p, 0) for p in s.paragraphs)

        for i, (text, level) in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = text
            p.level = min(level, 4)
            p.font.size = Pt(20 - min(level, 2) * 2)

    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))
    return len(deck.slides)


def main() -> int:
    ap = argparse.ArgumentParser(description="md/docx -> pptx")
    ap.add_argument("--input", required=True, help="path to .md or .docx")
    ap.add_argument("--output", required=True, help="path to output .pptx")
    ap.add_argument("--template", default=None, help="optional .pptx master")
    args = ap.parse_args()

    inp = Path(args.input)
    if not inp.exists():
        print(f"input not found: {inp}", file=sys.stderr)
        return 1

    if inp.suffix.lower() == ".docx":
        text = parse_docx_to_markdown(inp)
    else:
        text = inp.read_text(encoding="utf-8")

    deck = parse_markdown(text)
    if not deck.cover_title and not deck.slides:
        print("no content parsed; check that input has '# title' and '## sections'",
              file=sys.stderr)
        return 2

    template = Path(args.template) if args.template else None
    n = render_deck(deck, Path(args.output), template)
    print(f"OK -> {args.output} (cover + {n} slides)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
