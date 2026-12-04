---
name: "doc"
description: "Use when the task involves reading, creating, or editing `.docx` documents, especially when formatting or layout fidelity matters; prefer `python-docx` plus the bundled `scripts/render_docx.py` for visual checks."
---


# DOCX Skill

## When to use
- Read or review DOCX content where layout matters (tables, diagrams, pagination).
- Create or edit DOCX files with professional formatting.
- Validate visual layout before delivery.

## Workflow
1. Prefer visual review (layout, tables, diagrams). Convert with `office2pdf.py`, then `pdftotext -layout` or `pdftoppm`. If those commands are missing, say which one and stop. Do not install them.
2. Use `python-docx` for edits and structured creation (headings, styles, tables, lists).
3. After each meaningful change, re-render and inspect the pages.
4. If visual review is not possible, extract text with `python-docx` as a fallback and call out layout risk.
5. Keep intermediate outputs organized and clean up after final approval.

## Temp and output conventions

Use `mktemp -d` for intermediate files. Write the finished file in the department output directory from the system prompt. When a PDF is required, run `python3 /opt/company/office2pdf.py`. Do not create `tmp/docs/` or `output/doc/`.

## Dependencies

python-docx, LibreOffice, and Poppler are already installed. Do not run a package installer. If a command is missing, tell the user its name and stop.

## Environment
No required environment variables.

## Rendering

Prefer `python3 /opt/company/office2pdf.py <file.docx>`. To inspect text, run `pdftotext -layout <file.pdf> -`. To inspect pages as images, run `pdftoppm -png`. `scripts/render_docx.py` is an optional helper when Poppler's Python bindings are already present.

## Quality expectations
- Deliver a client-ready document: consistent typography, spacing, margins, and clear hierarchy.
- Avoid formatting defects: clipped/overlapping text, broken tables, unreadable characters, or default-template styling.
- Charts, tables, and visuals must be legible in rendered pages with correct alignment.
- Use ASCII hyphens only. Avoid U+2011 (non-breaking hyphen) and other Unicode dashes.
- Citations and references must be human-readable; never leave tool tokens or placeholder strings.

## Final checks
- Re-render and inspect every page at 100% zoom before final delivery.
- Fix any spacing, alignment, or pagination issues and repeat the render loop.
- Confirm there are no leftovers (temp files, duplicate renders) unless the user asks to keep them.
