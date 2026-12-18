# xgen_doc2chunk/__init__.py
"""
xgen_doc2chunk Library

A document processing and chunking library for AI applications.

Package Structure:
- core: Document processing core module
    - DocumentProcessor: Main document processing class
    - processor: Individual document type handlers (PDF, DOCX, PPT, Excel, HWP, etc.)
    - functions: Utility functions

- chunking: Text chunking module
    - Text splitting and chunking logic
    - Table-preserving chunking
    - Page-based chunking

Usage:
    from xgen_doc2chunk import DocumentProcessor
    
    processor = DocumentProcessor()
    text = processor.extract_text("document.pdf")
    result = processor.extract_chunks("document.pdf", chunk_size=1000)
"""

from importlib.metadata import version, PackageNotFoundError

try:
    __version__ = version("xgen-doc2chunk")
except PackageNotFoundError:
    __version__ = "0.1.0"  # fallback for development

# Expose core classes at top level
from xgen_doc2chunk.core import DocumentProcessor
from xgen_doc2chunk.core.failure import LayoutExtractionError, detect_failure_marker

# Explicit subpackages
from xgen_doc2chunk import core
from xgen_doc2chunk import chunking

__all__ = [
    "__version__",
    # Core classes
    "DocumentProcessor",
    "LayoutExtractionError",
    "detect_failure_marker",
    # Subpackages
    "core",
    "chunking",
]
