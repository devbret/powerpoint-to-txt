from pathlib import Path
from typing import List

from .config import SUPPORTED_EXTENSIONS


def find_powerpoint_files(input_dir: Path, recursive: bool) -> List[Path]:
    pattern = "**/*" if recursive else "*"

    files = [
        path
        for path in input_dir.glob(pattern)
        if path.is_file()
        and path.suffix.lower() in SUPPORTED_EXTENSIONS
        and not path.name.startswith("~$")
    ]

    return sorted(files)
