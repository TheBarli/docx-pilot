"""Assembled LiveLibreOfficeEngine combining Read, Edit, Format, and Media mixins."""

from src.live_lo.tools_edit import EditTools
from src.live_lo.tools_format import FormatTools
from src.live_lo.tools_media import MediaTools
from src.live_lo.tools_read import ReadTools


class LiveLibreOfficeEngine(ReadTools, EditTools, FormatTools, MediaTools):
    """Live LibreOffice Writer UNO backend implementing all live tools."""
    pass
