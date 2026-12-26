"""Studio format registry. Adapters select editable content in playback order."""

from pathlib import Path

from .office_word import Word
from .office_powerpoint import PowerPoint
from .office_excel import Excel


FORMATS = {".docx": Word, ".doc": Word, ".pptx": PowerPoint, ".ppt": PowerPoint,
           ".xlsx": Excel, ".xls": Excel}


def adapter_for(source):
    suffix = Path(source).suffix.lower()
    if suffix not in FORMATS:
        raise ValueError(f"Unsupported Studio input. Choose one of {', '.join(FORMATS)}")
    return FORMATS[suffix]
