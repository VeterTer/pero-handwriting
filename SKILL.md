---
name: pero-handwriting
description: Convert a user-provided TXT or DOCX into a handwritten-style PDF locally. Use for рукописный конспект, рукописный Word, and when asked to use «Перо». Do not substitute this for a specifically requested external service without explaining the change.
---

# Перо

Run the CLI with the exact authorized input and a new output file. Use the same computer that holds the input or materialize the selected Library attachment there. Do not copy previous documents, names or group numbers into a new job.

```bash
python pero.py input.docx -o output.pdf --style cursive --background grid --ink blue --graph-mm 120 --graphs vector
```

- TXT and DOCX produce PDFs with an embedded Cyrillic handwriting font. DOCX requires LibreOffice. See [README.md](README.md) for all settings.
- For DOCX, reformat the prose without synthetic bold, preserve equation structures and tables, and center standalone images. Trace compatible monochrome charts to vector contours; report any raster images that remain. Do not claim to reconstruct math from the graph. Do not treat generated appearance or extracted PDF text as a mathematical correctness check.
- Use `--heading` only with the user's exact wording. It replaces a recognized blank student field near the top, otherwise prepends the heading.
- For a previous output edit, prefer changing only the requested section of that PDF when possible. The CLI produces a new layout, not a byte-for-byte edit.
- After export, review pages with charts and complex math, check the last page, then deliver the PDF. If you have not verified visual fidelity, say so. Report unsupported external objects; do not strip document content silently to make the converter succeed.
