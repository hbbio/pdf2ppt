# pdf2ppt

Convert a PDF into a PowerPoint (.pptx) by rendering each page to a PNG and placing one image per slide.

Some people keep asking for Powerpoints, but Powerpoint renders a lot of things (fonts, etc.) so poorly it breaks.

## Features
- One slide per page; slide size is derived from page 1
- Handles rotated pages correctly
- Supports encrypted PDFs (password via flag)
- Page-size mismatches: `contain` (letterbox) or `stretch` (distort)

## Requirements
- Python >= 3.11
- Dependencies: PyMuPDF, python-pptx, Pillow

## Install
With `uv`:

```bash
uv sync
```

With `pip`:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .
```

## Usage

```bash
python main.py input.pdf output.pptx
```

Common options:
- `--dpi 300` Render DPI (higher is sharper but larger files)
- `--png-dir ./pngs` Write rendered PNGs to a specific directory
- `--keep-pngs` Keep PNGs when using a temp dir
- `--on-mismatch contain|stretch` How to handle pages with different sizes
- `--alpha` Render PNGs with transparency (larger files)
- `--password 'secret'` Password for encrypted PDFs
- `--overwrite` Overwrite output if it exists
- `--verbose` Verbose logging

Example:

```bash
python main.py deck.pdf deck.pptx --dpi 200 --on-mismatch contain --overwrite
```

## Notes
- Output slides are images, so text is not editable in PowerPoint.
- Large PDFs at high DPI can produce big PPTX files.
