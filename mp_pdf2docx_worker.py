"""
Safe standalone multi-core pdf2docx worker.
Running pdf2docx multi_processing=True inside its own clean __main__ subprocess
avoids Windows 'spawn' re-import issues with FastAPI/Uvicorn and speeds up
long PDFs (12+ pages) by 3-4x on multi-core CPUs.

Usage:
  python mp_pdf2docx_worker.py <pdf_path> <docx_path> <cpu_count> <clip_res_ratio>
"""

import multiprocessing
import sys


def main() -> None:
    if len(sys.argv) < 5:
        print("Usage: python mp_pdf2docx_worker.py <pdf> <docx> <cpus> <clip_ratio>", file=sys.stderr)
        sys.exit(2)

    pdf_path = sys.argv[1]
    docx_path = sys.argv[2]
    cpu_count = max(2, int(sys.argv[3]))
    clip_ratio = float(sys.argv[4])

    from pdf2docx import Converter

    cv = Converter(pdf_path)
    try:
        cv.convert(
            docx_path,
            start=0,
            end=None,
            multi_processing=True,
            cpu_count=cpu_count,
            parse_lattice_table=True,
            parse_stream_table=True,
            delete_end_line_hyphen=False,
            clip_image_res_ratio=clip_ratio,
            float_image_ignorable_gap=5.0,
            min_section_height=18.0,
        )
    finally:
        cv.close()


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()
