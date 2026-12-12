from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional


@dataclass
class ExtractedSlide:
    slide_number: int
    text_blocks: List[str]


@dataclass
class ExtractedPresentation:
    source_path: Path
    converted_path: Optional[Path]
    slides: List[ExtractedSlide]
    error: str = ""
