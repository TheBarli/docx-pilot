"""Core OpenXML and python-docx Engine for headless operations assembled via mixins."""

from __future__ import annotations

from docx_pilot.headless.tools_clean import CleanTools
from docx_pilot.headless.tools_compose import ComposeTools
from docx_pilot.headless.tools_edit import EditTools
from docx_pilot.headless.tools_format import FormatTools
from docx_pilot.headless.tools_headers import HeaderFooterTools
from docx_pilot.headless.tools_media import MediaTools
from docx_pilot.headless.tools_read import ReadTools
from docx_pilot.headless.tools_table import TableTools


class DocxEngine(ReadTools, ComposeTools, EditTools, FormatTools, TableTools, CleanTools, HeaderFooterTools, MediaTools):
    """Low-level engine for Word document inspection, composition, and XML mutation."""
    pass
