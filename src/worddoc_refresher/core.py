"""Core functionality for merging fragmented placeholders in Word documents."""

from typing import Dict, List, Set, Tuple

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

from .utils import build_char_to_run_map, copy_run_formatting, find_all_occurrences


def merge_paragraph_runs(paragraph: Paragraph, placeholders: List[str]) -> int:
    """
    Selectively merge runs in a paragraph that contain fragmented placeholders.

    This function only merges runs that fragment a placeholder, leaving all other
    runs untouched to preserve formatting.

    Args:
        paragraph: A python-docx Paragraph object
        placeholders: List of exact placeholder strings to look for

    Returns:
        Number of placeholders that were merged
    """
    runs = paragraph.runs
    if not runs:
        return 0

    # Build mapping from character position to run index
    char_to_run_map, run_start_positions, full_text = build_char_to_run_map(runs)

    if not full_text:
        return 0

    # Find all placeholder occurrences and identify fragmented ones
    merge_operations = []  # List of (start_run_idx, end_run_idx, placeholder, start_pos, end_pos)

    for placeholder in placeholders:
        positions = find_all_occurrences(full_text, placeholder)

        for start_pos in positions:
            end_pos = start_pos + len(placeholder)

            if start_pos >= len(char_to_run_map) or end_pos > len(char_to_run_map):
                continue

            # Determine which runs contain this placeholder
            start_run_idx = char_to_run_map[start_pos]
            end_run_idx = char_to_run_map[end_pos - 1]

            # Only merge if placeholder spans multiple runs
            if start_run_idx != end_run_idx:
                merge_operations.append(
                    (start_run_idx, end_run_idx, placeholder, start_pos, end_pos)
                )

    if not merge_operations:
        return 0

    # Sort by start position to process in order
    merge_operations.sort(key=lambda x: x[3])

    # Execute merge operations
    # We need to be careful not to break indices as we modify runs
    merged_count = 0
    runs_to_remove = set()

    for start_run_idx, end_run_idx, placeholder, start_pos, end_pos in merge_operations:
        # Skip if any of the runs were already marked for removal
        if any(idx in runs_to_remove for idx in range(start_run_idx, end_run_idx + 1)):
            continue

        # Calculate position within first run
        pos_in_first_run = start_pos - run_start_positions[start_run_idx]

        # Calculate position within last run
        chars_before_last_run = run_start_positions[end_run_idx]
        pos_in_last_run = end_pos - chars_before_last_run

        # Build the new text for the first run
        first_run_text = runs[start_run_idx].text
        last_run_text = runs[end_run_idx].text

        # Text before placeholder (from first run)
        text_before = first_run_text[:pos_in_first_run]

        # Text after placeholder (from last run)
        text_after = last_run_text[pos_in_last_run:]

        # Set the new text in the first run
        runs[start_run_idx].text = text_before + placeholder + text_after

        # Mark intermediate runs for removal (clear their text first)
        for idx in range(start_run_idx + 1, end_run_idx + 1):
            runs[idx].text = ""
            runs_to_remove.add(idx)

        merged_count += 1

    # Remove the marked runs
    for idx in sorted(runs_to_remove, reverse=True):
        paragraph._element.remove(runs[idx]._element)

    return merged_count


def process_table(table: Table, placeholders: List[str]) -> int:
    """
    Process all cells in a table, including nested tables.

    Args:
        table: A python-docx Table object
        placeholders: List of exact placeholder strings to look for

    Returns:
        Number of placeholders that were merged
    """
    merged_count = 0

    for row in table.rows:
        for cell in row.cells:
            # Process paragraphs in cell
            for paragraph in cell.paragraphs:
                merged_count += merge_paragraph_runs(paragraph, placeholders)

            # Process nested tables
            for nested_table in cell.tables:
                merged_count += process_table(nested_table, placeholders)

    return merged_count


def process_document_part(paragraphs: List[Paragraph], placeholders: List[str]) -> int:
    """
    Process paragraphs from any document part (body, header, footer).

    Args:
        paragraphs: List of Paragraph objects
        placeholders: List of exact placeholder strings to look for

    Returns:
        Number of placeholders that were merged
    """
    merged_count = 0
    for paragraph in paragraphs:
        merged_count += merge_paragraph_runs(paragraph, placeholders)
    return merged_count


def refresh_document(
    input_path: str,
    output_path: str,
    placeholders: List[str],
) -> Dict[str, int]:
    """
    Main function to refresh a Word document by merging fragmented placeholders.

    This function processes the entire document including body, tables, headers,
    and footers. It selectively merges only the runs that fragment placeholders,
    preserving all other formatting.

    Args:
        input_path: Path to input .docx file
        output_path: Path to save processed .docx file
        placeholders: List of exact placeholder strings

    Returns:
        Dictionary with statistics about the operation:
        - paragraphs_with_merges: Number of paragraphs that had merges
        - tables_with_merges: Number of tables that had merges
        - total_merges: Total number of placeholder merges performed
        - headers_processed: Number of headers processed
        - footers_processed: Number of footers processed

    Raises:
        FileNotFoundError: If input file doesn't exist
        ValueError: If placeholders list is empty
    """
    if not placeholders:
        raise ValueError("Placeholders list cannot be empty")

    # Sort placeholders by length (longest first) to handle overlaps
    # e.g., "LOANMT" should be matched before "LOAN"
    placeholders = sorted(set(placeholders), key=len, reverse=True)

    # Load document
    doc = Document(input_path)

    stats = {
        "paragraphs_with_merges": 0,
        "tables_with_merges": 0,
        "total_merges": 0,
        "headers_processed": 0,
        "footers_processed": 0,
    }

    # Process body paragraphs
    for paragraph in doc.paragraphs:
        merged = merge_paragraph_runs(paragraph, placeholders)
        if merged > 0:
            stats["paragraphs_with_merges"] += 1
            stats["total_merges"] += merged

    # Process tables
    for table in doc.tables:
        merged = process_table(table, placeholders)
        if merged > 0:
            stats["tables_with_merges"] += 1
            stats["total_merges"] += merged

    # Process headers and footers
    for section in doc.sections:
        # Headers
        if section.header:
            merged = process_document_part(section.header.paragraphs, placeholders)
            if merged > 0:
                stats["headers_processed"] += 1
                stats["total_merges"] += merged

        # Footers
        if section.footer:
            merged = process_document_part(section.footer.paragraphs, placeholders)
            if merged > 0:
                stats["footers_processed"] += 1
                stats["total_merges"] += merged

    # Save the processed document
    doc.save(output_path)

    return stats
