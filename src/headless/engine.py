"""Core OpenXML and python-docx Engine for headless operations assembled via mixins."""

from __future__ import annotations

from src.headless.tools_clean import CleanTools
from src.headless.tools_compose import ComposeTools
from src.headless.tools_edit import EditTools
from src.headless.tools_format import FormatTools
from src.headless.tools_headers import HeaderFooterTools
from src.headless.tools_media import MediaTools
from src.headless.tools_read import ReadTools
from src.headless.tools_table import TableTools


class DocxEngine(ReadTools, ComposeTools, EditTools, FormatTools, TableTools, CleanTools, HeaderFooterTools, MediaTools):
    """Low-level engine for Word document inspection, composition, and XML mutation."""
    pass
