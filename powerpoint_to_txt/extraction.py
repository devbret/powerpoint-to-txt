import hashlib
import logging
from pathlib import Path
from typing import List, Optional

from pptx import Presentation
from pptx.shapes.group import GroupShape

from .charts import extract_text_from_chart
from .conversion import convert_ppt_to_pptx
from .models import ExtractedPresentation, ExtractedSlide


def short_hash(text: str, length: int = 8) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:length]


def extract_text_from_shape(shape) -> List[str]:
    text_blocks: List[str] = []

    if hasattr(shape, "text") and shape.text:
        text = shape.text.strip()

        if text:
            text_blocks.append(text)

    if shape.has_table:
        table_lines = []

        for row in shape.table.rows:
            cells = []

            for cell in row.cells:
                cell_text = cell.text.strip()

                if cell_text:
                    cells.append(cell_text)

            if cells:
                table_lines.append(" | ".join(cells))

        if table_lines:
            text_blocks.append("\n".join(table_lines))

    if shape.has_chart:
        chart_lines = extract_text_from_chart(shape.chart)

        if chart_lines:
            text_blocks.append("[Chart]\n" + "\n".join(chart_lines))

    if isinstance(shape, GroupShape):
        for grouped_shape in shape.shapes:
            text_blocks.extend(extract_text_from_shape(grouped_shape))

    return text_blocks


def extract_notes_text(slide) -> List[str]:
    notes_blocks: List[str] = []

    if not slide.has_notes_slide:
        return notes_blocks

    notes_slide = slide.notes_slide

    for paragraph in notes_slide.notes_text_frame.paragraphs:
        paragraph_text = paragraph.text.strip()

        if paragraph_text:
            notes_blocks.append(paragraph_text)

    return notes_blocks


def extract_text_from_pptx(pptx_path: Path, logger: logging.Logger) -> List[ExtractedSlide]:
    presentation = Presentation(str(pptx_path))

    extracted_slides: List[ExtractedSlide] = []

    for slide_index, slide in enumerate(presentation.slides, start=1):
        text_blocks: List[str] = []

        for shape in slide.shapes:
            try:
                text_blocks.extend(extract_text_from_shape(shape))
            except Exception as exc:
                logger.warning(
                    "Skipping unreadable shape on slide %d of %s: %s",
                    slide_index,
                    pptx_path,
                    exc,
                )

        try:
            notes_blocks = extract_notes_text(slide)
        except Exception as exc:
            notes_blocks = []
            logger.warning(
                "Failed to extract speaker notes on slide %d of %s: %s",
                slide_index,
                pptx_path,
                exc,
            )

        if notes_blocks:
            text_blocks.append("[Speaker Notes]\n" + "\n".join(notes_blocks))

        cleaned_blocks = []

        for block in text_blocks:
            cleaned = "\n".join(
                line.strip()
                for line in block.splitlines()
                if line.strip()
            )

            if cleaned:
                cleaned_blocks.append(cleaned)

        extracted_slides.append(
            ExtractedSlide(
                slide_number=slide_index,
                text_blocks=cleaned_blocks,
            )
        )

    return extracted_slides


def extract_presentation(
    source_path: Path,
    temp_dir: Path,
    logger: logging.Logger,
) -> ExtractedPresentation:
    converted_path: Optional[Path] = None

    try:
        if source_path.suffix.lower() == ".pptx":
            slides = extract_text_from_pptx(source_path, logger)

        elif source_path.suffix.lower() == ".ppt":
            conversion_dir = temp_dir / f"converted_{source_path.stem}_{short_hash(str(source_path))}"
            conversion_dir.mkdir(parents=True, exist_ok=True)

            converted_path = convert_ppt_to_pptx(
                ppt_path=source_path,
                conversion_dir=conversion_dir,
                logger=logger,
            )

            slides = extract_text_from_pptx(converted_path, logger)

        else:
            raise ValueError(f"Unsupported file type: {source_path.suffix}")

        return ExtractedPresentation(
            source_path=source_path,
            converted_path=converted_path,
            slides=slides,
        )

    except Exception as exc:
        logger.error("Failed to extract text from %s: %s", source_path, exc)

        return ExtractedPresentation(
            source_path=source_path,
            converted_path=converted_path,
            slides=[],
            error=str(exc),
        )
