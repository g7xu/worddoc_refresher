"""Utility functions for word document processing."""

from typing import List, Tuple

from docx.text.run import Run


def find_all_occurrences(text: str, substring: str) -> List[int]:
    """
    Find all starting positions of a substring in text.

    Args:
        text: The text to search in
        substring: The substring to find

    Returns:
        List of starting positions
    """
    positions = []
    start = 0
    while True:
        pos = text.find(substring, start)
        if pos == -1:
            break
        positions.append(pos)
        start = pos + 1
    return positions


def build_char_to_run_map(runs: List[Run]) -> Tuple[List[int], List[int], str]:
    """
    Build a mapping from character position to run index.

    Args:
        runs: List of Run objects from a paragraph

    Returns:
        Tuple of (char_to_run_map, run_start_positions, full_text)
        - char_to_run_map: List where index is char position, value is run index
        - run_start_positions: List where index is run index, value is starting char position
        - full_text: Concatenated text from all runs
    """
    char_to_run_map = []
    run_start_positions = []
    position = 0
    run_texts = []

    for run_idx, run in enumerate(runs):
        run_text = run.text
        run_texts.append(run_text)
        run_start_positions.append(position)
        char_to_run_map.extend([run_idx] * len(run_text))
        position += len(run_text)

    full_text = "".join(run_texts)
    return char_to_run_map, run_start_positions, full_text


def copy_run_formatting(source_run: Run, target_run: Run) -> None:
    """
    Copy formatting from source run to target run.

    Args:
        source_run: Run to copy formatting from
        target_run: Run to apply formatting to
    """
    target_run.bold = source_run.bold
    target_run.italic = source_run.italic
    target_run.underline = source_run.underline

    # Copy font properties
    if source_run.font.name:
        target_run.font.name = source_run.font.name
    if source_run.font.size:
        target_run.font.size = source_run.font.size
    if source_run.font.color and source_run.font.color.rgb:
        target_run.font.color.rgb = source_run.font.color.rgb
