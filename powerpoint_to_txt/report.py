from pathlib import Path
from typing import List

from .models import ExtractedPresentation


def write_combined_text_file(
    output_path: Path,
    presentations: List[ExtractedPresentation],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    total_files = len(presentations)
    successful_files = sum(1 for item in presentations if not item.error)
    failed_files = sum(1 for item in presentations if item.error)
    total_slides = sum(len(item.slides) for item in presentations)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("POWERPOINT TEXT EXTRACTION\n")
        f.write("=" * 80 + "\n")
        f.write(f"Total files processed: {total_files}\n")
        f.write(f"Successful files: {successful_files}\n")
        f.write(f"Failed files: {failed_files}\n")
        f.write(f"Total slides extracted: {total_slides}\n")
        f.write("=" * 80 + "\n\n")

        for presentation in presentations:
            f.write("\n")
            f.write("#" * 80 + "\n")
            f.write(f"FILE: {presentation.source_path}\n")

            if presentation.converted_path:
                f.write(f"CONVERTED_FROM_PPT_TO: {presentation.converted_path}\n")

            if presentation.error:
                f.write(f"ERROR: {presentation.error}\n")
                f.write("#" * 80 + "\n\n")
                continue

            f.write(f"SLIDES: {len(presentation.slides)}\n")
            f.write("#" * 80 + "\n\n")

            for slide in presentation.slides:
                f.write("-" * 80 + "\n")
                f.write(f"SLIDE {slide.slide_number}\n")
                f.write("-" * 80 + "\n")

                if not slide.text_blocks:
                    f.write("[No extractable text found]\n\n")
                    continue

                for block in slide.text_blocks:
                    f.write(block)
                    f.write("\n\n")
