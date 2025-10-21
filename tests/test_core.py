"""Tests for core merge functionality."""

import pytest
from docx import Document
from docx.shared import Pt, RGBColor

from worddoc_refresher.core import merge_paragraph_runs, process_table, refresh_document
from worddoc_refresher.utils import build_char_to_run_map, find_all_occurrences


class TestUtils:
    """Test utility functions."""

    def test_find_all_occurrences(self):
        """Test finding all occurrences of a substring."""
        text = "LOAN and LOANMT and LOAN again"

        # Find LOAN (should find 3 occurrences)
        positions = find_all_occurrences(text, "LOAN")
        assert len(positions) == 3
        assert positions == [0, 9, 24]

        # Find LOANMT (should find 1 occurrence)
        positions = find_all_occurrences(text, "LOANMT")
        assert len(positions) == 1
        assert positions == [9]

    def test_build_char_to_run_map(self):
        """Test building character-to-run mapping."""
        doc = Document()
        paragraph = doc.add_paragraph()

        # Add three runs
        run1 = paragraph.add_run("Hello ")
        run2 = paragraph.add_run("World")
        run3 = paragraph.add_run("!")

        char_map, run_starts, full_text = build_char_to_run_map(paragraph.runs)

        assert full_text == "Hello World!"
        assert run_starts == [0, 6, 11]

        # Check that character positions map to correct runs
        assert char_map[0] == 0  # 'H' is in run 0
        assert char_map[5] == 0  # ' ' is in run 0
        assert char_map[6] == 1  # 'W' is in run 1
        assert char_map[10] == 1  # 'd' is in run 1
        assert char_map[11] == 2  # '!' is in run 2


class TestMergeParagraphRuns:
    """Test the core merge_paragraph_runs function."""

    def test_no_merge_needed_single_run(self):
        """Test that single run with placeholder is not modified."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("Text with PLACEHOLDER here")

        original_run_count = len(paragraph.runs)
        merged = merge_paragraph_runs(paragraph, ["PLACEHOLDER"])

        assert merged == 0
        assert len(paragraph.runs) == original_run_count
        assert paragraph.text == "Text with PLACEHOLDER here"

    def test_merge_two_runs(self):
        """Test merging placeholder split across two runs."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("Text with PLACE")
        paragraph.add_run("HOLDER here")

        assert paragraph.text == "Text with PLACEHOLDER here"
        assert len(paragraph.runs) == 2

        merged = merge_paragraph_runs(paragraph, ["PLACEHOLDER"])

        assert merged == 1
        assert paragraph.text == "Text with PLACEHOLDER here"
        # After merge, second run should be removed
        assert len(paragraph.runs) == 1

    def test_merge_multiple_runs(self):
        """Test merging placeholder split across multiple runs."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("Start ")
        paragraph.add_run("LO")
        paragraph.add_run("AN")
        paragraph.add_run("MT")
        paragraph.add_run(" End")

        assert paragraph.text == "Start LOANMT End"
        assert len(paragraph.runs) == 5

        merged = merge_paragraph_runs(paragraph, ["LOANMT"])

        assert merged == 1
        assert paragraph.text == "Start LOANMT End"
        # Runs 2, 3, 4 should be consolidated into run 1
        assert len(paragraph.runs) == 2

    def test_multiple_placeholders_same_paragraph(self):
        """Test multiple different placeholders in same paragraph."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("AN is ")
        paragraph.add_run("BO")
        paragraph.add_run("RROWER")

        assert paragraph.text == "LOAN is BORROWER"

        merged = merge_paragraph_runs(paragraph, ["LOAN", "BORROWER"])

        assert merged == 2
        assert paragraph.text == "LOAN is BORROWER"

    def test_overlapping_placeholder_names(self):
        """Test handling of overlapping placeholder names (LOAN vs LOANMT)."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("ANMT value")

        assert paragraph.text == "LOANMT value"

        # LOANMT should match first (because it's longer), not LOAN
        merged = merge_paragraph_runs(paragraph, ["LOANMT", "LOAN"])

        assert merged == 1
        assert paragraph.text == "LOANMT value"

    def test_empty_paragraph(self):
        """Test handling of empty paragraph."""
        doc = Document()
        paragraph = doc.add_paragraph()

        merged = merge_paragraph_runs(paragraph, ["PLACEHOLDER"])

        assert merged == 0

    def test_placeholder_not_present(self):
        """Test when placeholder is not in the paragraph."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("Some ")
        paragraph.add_run("text here")

        original_run_count = len(paragraph.runs)
        merged = merge_paragraph_runs(paragraph, ["NOTFOUND"])

        assert merged == 0
        assert len(paragraph.runs) == original_run_count


class TestProcessTable:
    """Test table processing functionality."""

    def test_process_simple_table(self):
        """Test processing placeholders in table cells."""
        doc = Document()
        table = doc.add_table(rows=2, cols=2)

        # Add fragmented placeholder in first cell
        cell = table.cell(0, 0)
        para = cell.paragraphs[0]
        para.add_run("LO")
        para.add_run("AN")

        # Add normal text in second cell
        cell = table.cell(0, 1)
        cell.text = "Normal"

        merged = process_table(table, ["LOAN"])

        assert merged == 1
        assert table.cell(0, 0).text == "LOAN"
        assert table.cell(0, 1).text == "Normal"


class TestRefreshDocument:
    """Test the main refresh_document function."""

    def test_refresh_document_basic(self, tmp_path):
        """Test basic document refresh functionality."""
        # Create a test document
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("AN")

        input_path = tmp_path / "test_input.docx"
        output_path = tmp_path / "test_output.docx"
        doc.save(input_path)

        # Process the document
        stats = refresh_document(str(input_path), str(output_path), ["LOAN"])

        assert stats["total_merges"] == 1
        assert stats["paragraphs_with_merges"] == 1

        # Verify output file was created
        assert output_path.exists()

        # Load and verify the output
        output_doc = Document(output_path)
        assert output_doc.paragraphs[0].text == "LOAN"

    def test_refresh_document_empty_placeholders(self, tmp_path):
        """Test that empty placeholder list raises error."""
        doc = Document()
        doc.add_paragraph("Test")

        input_path = tmp_path / "test_input.docx"
        output_path = tmp_path / "test_output.docx"
        doc.save(input_path)

        with pytest.raises(ValueError, match="cannot be empty"):
            refresh_document(str(input_path), str(output_path), [])

    def test_refresh_document_sorts_placeholders_by_length(self, tmp_path):
        """Test that placeholders are sorted by length to handle overlaps."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("ANMT")

        input_path = tmp_path / "test_input.docx"
        output_path = tmp_path / "test_output.docx"
        doc.save(input_path)

        # Pass placeholders in wrong order (short first)
        stats = refresh_document(
            str(input_path), str(output_path), ["LOAN", "LOANMT"]  # LOAN is shorter
        )

        # Should still match LOANMT (not LOAN)
        output_doc = Document(output_path)
        assert output_doc.paragraphs[0].text == "LOANMT"
