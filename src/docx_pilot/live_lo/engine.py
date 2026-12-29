"""Assembled LiveLibreOfficeEngine combining Read, Edit, Format, and Media mixins."""

from docx_pilot.live_lo.tools_clean import CleanTools
from docx_pilot.live_lo.tools_compose import ComposeTools
from docx_pilot.live_lo.tools_edit import EditTools
from docx_pilot.live_lo.tools_format import FormatTools
from docx_pilot.live_lo.tools_headers import HeaderFooterTools
from docx_pilot.live_lo.tools_media import MediaTools
from docx_pilot.live_lo.tools_read import ReadTools
from docx_pilot.live_lo.tools_table import TableTools


class LiveLibreOfficeEngine(ReadTools, ComposeTools, EditTools, FormatTools, TableTools, CleanTools, HeaderFooterTools, MediaTools):
    """Live LibreOffice Writer UNO backend implementing all live tools."""
    pass
