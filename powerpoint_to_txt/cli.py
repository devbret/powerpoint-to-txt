import argparse
import tempfile
from pathlib import Path
from typing import List

from .config import (
    HARDCODED_INPUT_DIR,
    HARDCODED_LOG_FILE,
    HARDCODED_OUTPUT_FILE,
    HARDCODED_RECURSIVE,
)
from .conversion import libreoffice_available
from .discovery import find_powerpoint_files
from .extraction import extract_presentation
from .logging_setup import setup_logger
from .models import ExtractedPresentation
from .report import write_combined_text_file


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Batch extract text from .ppt and .pptx files into one combined .txt file."
    )

    parser.add_argument(
        "--input-dir",
        default=None,
        help=(
            "Optional directory containing .ppt and .pptx files. "
            "If omitted, HARDCODED_INPUT_DIR is used."
        ),
    )

    parser.add_argument(
        "--output-file",
        default=None,
        help=(
            "Optional path to the combined output .txt file. "
            "If omitted, HARDCODED_OUTPUT_FILE is used."
        ),
    )

    parser.add_argument(
        "--log-file",
        default=None,
        help=(
            "Optional path to the log file. "
            "If omitted, HARDCODED_LOG_FILE is used."
        ),
    )

    parser.add_argument(
        "--recursive",
        action="store_true",
        help=(
            "Recursively scan input directory. "
            "If omitted, HARDCODED_RECURSIVE is used."
        ),
    )

    return parser


def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()

    input_dir = Path(args.input_dir or HARDCODED_INPUT_DIR)
    output_file = Path(args.output_file or HARDCODED_OUTPUT_FILE)
    log_file = Path(args.log_file or HARDCODED_LOG_FILE)

    recursive = args.recursive or HARDCODED_RECURSIVE

    logger = setup_logger(log_file)

    logger.info("=== PowerPoint text extraction started ===")
    logger.info("Input directory: %s", input_dir.resolve())
    logger.info("Output file: %s", output_file.resolve())
    logger.info("Log file: %s", log_file.resolve())
    logger.info("Recursive: %s", recursive)

    if not input_dir.exists():
        raise SystemExit(f"Input directory does not exist: {input_dir}")

    files = find_powerpoint_files(input_dir=input_dir, recursive=recursive)

    if not files:
        raise SystemExit(f"No .ppt or .pptx files found in: {input_dir}")

    logger.info("Found %d PowerPoint files in %s", len(files), input_dir)

    has_ppt_files = any(path.suffix.lower() == ".ppt" for path in files)

    if has_ppt_files and not libreoffice_available():
        logger.warning(
            "Legacy .ppt files were found, but LibreOffice is not available. "
            ".ppt files will fail unless LibreOffice is installed."
        )

    presentations: List[ExtractedPresentation] = []

    with tempfile.TemporaryDirectory() as temp_root:
        temp_dir = Path(temp_root)

        for index, file_path in enumerate(files, start=1):
            print(f"[{index}/{len(files)}] Extracting: {file_path}")
            logger.info("Extracting file %d/%d: %s", index, len(files), file_path)

            extracted = extract_presentation(
                source_path=file_path,
                temp_dir=temp_dir,
                logger=logger,
            )

            presentations.append(extracted)

    write_combined_text_file(
        output_path=output_file,
        presentations=presentations,
    )

    successful = sum(1 for item in presentations if not item.error)
    failed = sum(1 for item in presentations if item.error)

    logger.info("Extraction complete. Output written to: %s", output_file)
    logger.info(
        "Summary: total=%d successful=%d failed=%d",
        len(presentations),
        successful,
        failed,
    )
    logger.info("=== PowerPoint text extraction finished ===\n")

    print(f"Text written to: {output_file.resolve()}")
    print(f"Summary: total={len(presentations)}, successful={successful}, failed={failed}")

    if failed:
        raise SystemExit(1)
