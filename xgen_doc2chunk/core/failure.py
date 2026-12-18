# xgen_doc2chunk/core/failure.py
"""
Failure markers and layout extraction errors.

``extract_text`` keeps its historical behaviour: some handlers return a marker string such as
``[PPT file processing failed: ...]`` instead of raising. Callers that must not index such a
string as document content can check it with :func:`detect_failure_marker`.

``extract_layout`` raises :class:`LayoutExtractionError` with one of the codes below, so the
caller can record why a file was not read instead of storing an empty or partial result.
"""
import re
from typing import Optional

#: Old binary Office file (OLE compound document, e.g. .ppt). Convert it to .pptx first.
LEGACY_FORMAT = "legacy_format"
#: The file could not be opened as the format its extension says (not a zip, broken package).
CORRUPT = "corrupt"
#: The extension is not handled by the requested function.
UNSUPPORTED_FORMAT = "unsupported_format"
#: The parser raised while reading a file it could open.
PARSER_EXCEPTION = "parser_exception"

FAILURE_CODES = (LEGACY_FORMAT, CORRUPT, UNSUPPORTED_FORMAT, PARSER_EXCEPTION)

OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_SIGNATURE = b"PK\x03\x04"

# "[PPT file processing failed: ...]", "[DOC file processing failed: ...]",
# "[DOCX processing failed: ...]" at the start of a line.
_FAILURE_MARKER_RX = re.compile(r"^\[([A-Za-z0-9 ]*?)(?: file)? processing failed: ?(.*?)\]?\s*$", re.M)


def detect_failure_marker(text: Optional[str]) -> Optional[str]:
    """Return the failure marker line when ``text`` is a handler failure marker, else ``None``.

    Only a text whose first non-blank line is a marker counts: a document that merely quotes
    the words "processing failed" in its body is not a failure.
    """
    if not text:
        return None
    stripped = text.lstrip()
    first = stripped.split("\n", 1)[0]
    match = _FAILURE_MARKER_RX.match(first)
    return first.strip() if match else None


def sniff_container(data: bytes) -> Optional[str]:
    """``"zip"``, ``"ole"`` or ``None`` from the first bytes of a file."""
    if data[:8] == OLE_SIGNATURE:
        return "ole"
    if data[:4] == ZIP_SIGNATURE:
        return "zip"
    return None


class LayoutExtractionError(ValueError):
    """A file could not be read into the layout IR.

    A subclass of ValueError, like the error extract_text raises for an unsupported format.

    Attributes:
        code: one of :data:`FAILURE_CODES`
        detail: short reason (no file content)
    """

    def __init__(self, code: str, detail: str = "") -> None:
        if code not in FAILURE_CODES:
            code = PARSER_EXCEPTION
        self.code = code
        self.detail = detail
        super().__init__(f"{code}: {detail}" if detail else code)


__all__ = [
    "LEGACY_FORMAT", "CORRUPT", "UNSUPPORTED_FORMAT", "PARSER_EXCEPTION", "FAILURE_CODES",
    "detect_failure_marker", "sniff_container", "LayoutExtractionError",
]
