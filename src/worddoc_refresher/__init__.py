"""Word Document Placeholder Refresher.

A tool to consolidate fragmented placeholders in Word documents,
making them compatible with simple text.replace() operations used by LLMs.
"""

from .core import merge_paragraph_runs, process_table, refresh_document

__version__ = "0.1.0"
__all__ = ["refresh_document", "merge_paragraph_runs", "process_table"]
