"""Create an image-only PowerPoint copy from slides or a PDF."""
from __future__ import annotations

import argparse
import shutil
import subprocess
import tempfile
from pathlib import Path
from contextlib import closing

import pypdfium2 as pdfium
from pptx import Presentation
from pptx.util import Inches

MAX_PIXELS = 36_000_000

def render_pdf(source: Path, target: Path, dpi: int) -> None:
    """Render each PDF page and fit it to a common PowerPoint slide canvas."""
    if not 72 <= dpi <= 300:
        raise ValueError("DPI must be between 72 and 300.")
    deck = Presentation()
    with pdfium.PdfDocument(source) as doc:
        if not len(doc):
            raise ValueError("PDF must be nonempty.")
        with closing(doc[0]) as first:
            first_width, first_height = first.get_size()
        # Common canvas preserving the first page's aspect ratio.
        scale = min(1.0, 40 * 72 / max(first_width, first_height))
        deck.slide_width = Inches(first_width / 72 * scale)
        deck.slide_height = Inches(first_height / 72 * scale)
        with tempfile.TemporaryDirectory(prefix="ppt-staticizer-") as tmp:
            for i, page in enumerate(doc):
                page_width, page_height = page.get_size()
                factor = dpi / 72
                if page_width * page_height * factor**2 > MAX_PIXELS:
                    raise ValueError(f"Page {i+1} is too large at this DPI.")
                with closing(page):
                    with closing(page.render(scale=factor)) as bitmap:
                        picture = bitmap.to_pil()
                        image = Path(tmp) / f"slide-{i+1}.png"
                        picture.save(image)
                        pixel_width, pixel_height = picture.size
                slide = deck.slides.add_slide(deck.slide_layouts[6])
                slide.background.fill.solid()
                from pptx.dml.color import RGBColor
                slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)
                width, height = int(deck.slide_width), int(deck.slide_height)
                ratio = min(width / pixel_width, height / pixel_height)
                iw, ih = round(pixel_width * ratio), round(pixel_height * ratio)
                slide.shapes.add_picture(str(image), (width-iw)//2, (height-ih)//2, width=iw, height=ih)
            deck.save(target)

def convert(source: Path, output: Path, dpi: int = 180, overwrite: bool = False) -> None:
    source, output = Path(source).resolve(), Path(output).resolve()
    if not source.is_file():
        raise ValueError("Input does not exist.")
    if source.suffix.lower() not in {".pptx", ".ppt", ".odp", ".pdf"}:
        raise ValueError("Input must be PPTX, PPT, ODP, or PDF.")
    if output.suffix.lower() != ".pptx" or source == output:
        raise ValueError("Choose a different .pptx output; the original is never overwritten.")
    if output.exists() and not overwrite:
        raise FileExistsError(f"{output} already exists; choose another name or use --overwrite.")
    if not output.parent.is_dir():
        raise ValueError("Output directory does not exist.")
    with tempfile.TemporaryDirectory(prefix="ppt-staticizer-") as temp:
        tempdir = Path(temp)
        pdf = source
        if source.suffix.lower() != ".pdf":
            office = shutil.which("soffice") or shutil.which("libreoffice")
            if not office:
                # Default Windows installation; otherwise users can export PDF first.
                possible = Path("C:/Program Files/LibreOffice/program/soffice.exe")
                if possible.is_file():
                    office = str(possible)
                else:
                    raise RuntimeError("LibreOffice not found. Install it or export a PDF first.")
            dest = tempdir / "pdf"
            dest.mkdir()
            profile = (tempdir / "lo-profile").as_uri()
            proc = subprocess.run([office, f"-env:UserInstallation={profile}", "--headless",
                                   "--convert-to", "pdf", "--outdir", str(dest), str(source)],
                                  capture_output=True, text=True, timeout=180, check=False)
            pdf = dest / (source.stem + ".pdf")
            if proc.returncode != 0 or not pdf.is_file():
                raise RuntimeError(f"LibreOffice could not export the slides: {proc.stderr.strip()}")
        # Stage on the same filesystem so failed conversions leave no partial output.
        with tempfile.TemporaryDirectory(prefix=".ppt-staticizer-", dir=output.parent) as staging:
            staged = Path(staging) / "result.pptx"
            render_pdf(pdf, staged, dpi)
            if output.exists() and not overwrite:
                raise FileExistsError(f"{output} already exists.")
            if overwrite:
                staged.replace(output)
            else:
                # Exclusive creation even if another process races to the same path.
                import os
                os.link(staged, output)
    print(f"Saved: {output}")

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("-o", "--output", type=Path, help="Default: INPUT_static.pptx")
    parser.add_argument("--dpi", type=int, default=180)
    parser.add_argument("--overwrite", action="store_true", help="Replace only an existing output")
    args = parser.parse_args()
    output = args.output or args.source.with_name(args.source.stem + "_static.pptx")
    try:
        convert(args.source, output, args.dpi, args.overwrite)
    except (OSError, ValueError, RuntimeError, subprocess.TimeoutExpired, pdfium.PdfiumError) as e:
        parser.exit(1, f"Error: {e}\n")

if __name__ == "__main__":
    main()
