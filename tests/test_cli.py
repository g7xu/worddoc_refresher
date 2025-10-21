"""Tests for CLI interface."""

import json
import sys
from pathlib import Path

import pytest
from docx import Document

from worddoc_refresher.cli import load_placeholders_from_file, main


class TestLoadPlaceholdersFromFile:
    """Test loading placeholders from JSON files."""

    def test_load_list_format(self, tmp_path):
        """Test loading placeholders from list format JSON."""
        json_file = tmp_path / "placeholders.json"
        placeholders = ["LOAN", "BORROWER", "AMOUNT"]

        with open(json_file, "w") as f:
            json.dump(placeholders, f)

        result = load_placeholders_from_file(str(json_file))

        assert result == placeholders

    def test_load_dict_format(self, tmp_path):
        """Test loading placeholders from dict format JSON."""
        json_file = tmp_path / "placeholders.json"
        placeholders_dict = {"LOAN": "$100,000", "BORROWER": "John Doe", "AMOUNT": "$50,000"}

        with open(json_file, "w") as f:
            json.dump(placeholders_dict, f)

        result = load_placeholders_from_file(str(json_file))

        assert set(result) == set(placeholders_dict.keys())

    def test_load_invalid_json(self, tmp_path):
        """Test handling of invalid JSON."""
        json_file = tmp_path / "invalid.json"

        with open(json_file, "w") as f:
            f.write("{ invalid json }")

        with pytest.raises(ValueError, match="Invalid JSON"):
            load_placeholders_from_file(str(json_file))

    def test_load_wrong_format(self, tmp_path):
        """Test handling of wrong JSON format (not list or dict)."""
        json_file = tmp_path / "wrong.json"

        with open(json_file, "w") as f:
            json.dump("string value", f)

        with pytest.raises(ValueError, match="Invalid JSON format"):
            load_placeholders_from_file(str(json_file))

    def test_load_nonexistent_file(self):
        """Test handling of nonexistent file."""
        with pytest.raises(FileNotFoundError):
            load_placeholders_from_file("/nonexistent/file.json")


class TestCLIIntegration:
    """Integration tests for CLI."""

    def test_cli_with_placeholders_arg(self, tmp_path, monkeypatch):
        """Test CLI with --placeholders argument."""
        # Create a test document
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("AN")

        input_path = tmp_path / "test.docx"
        doc.save(input_path)

        # Mock sys.argv
        monkeypatch.setattr(sys, "argv", ["worddoc-refresh", str(input_path), "-p", "LOAN"])

        # Run CLI
        main()

        # Check output file was created
        output_path = tmp_path / "test_refreshed.docx"
        assert output_path.exists()

        # Verify content
        output_doc = Document(output_path)
        assert output_doc.paragraphs[0].text == "LOAN"

    def test_cli_with_placeholders_file(self, tmp_path, monkeypatch):
        """Test CLI with --placeholders-file argument."""
        # Create test document
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("BO")
        paragraph.add_run("RROWER")

        input_path = tmp_path / "test.docx"
        doc.save(input_path)

        # Create placeholders file
        json_file = tmp_path / "placeholders.json"
        with open(json_file, "w") as f:
            json.dump(["BORROWER"], f)

        # Mock sys.argv
        monkeypatch.setattr(sys, "argv", ["worddoc-refresh", str(input_path), "-f", str(json_file)])

        # Run CLI
        main()

        # Check output
        output_path = tmp_path / "test_refreshed.docx"
        assert output_path.exists()

        output_doc = Document(output_path)
        assert output_doc.paragraphs[0].text == "BORROWER"

    def test_cli_custom_output_path(self, tmp_path, monkeypatch):
        """Test CLI with custom output path."""
        doc = Document()
        doc.add_paragraph().add_run("Test")

        input_path = tmp_path / "input.docx"
        output_path = tmp_path / "custom_output.docx"
        doc.save(input_path)

        monkeypatch.setattr(
            sys, "argv", ["worddoc-refresh", str(input_path), "-p", "TEST", "-o", str(output_path)]
        )

        main()

        assert output_path.exists()

    def test_cli_missing_input_file(self, monkeypatch, capsys):
        """Test CLI with missing input file."""
        monkeypatch.setattr(
            sys, "argv", ["worddoc-refresh", "/nonexistent/file.docx", "-p", "LOAN"]
        )

        with pytest.raises(SystemExit) as exc_info:
            main()

        assert exc_info.value.code == 1

        captured = capsys.readouterr()
        assert "not found" in captured.err

    def test_cli_no_placeholders_provided(self, tmp_path, monkeypatch, capsys):
        """Test CLI without providing placeholders."""
        doc = Document()
        doc.add_paragraph("Test")

        input_path = tmp_path / "test.docx"
        doc.save(input_path)

        monkeypatch.setattr(sys, "argv", ["worddoc-refresh", str(input_path)])

        with pytest.raises(SystemExit) as exc_info:
            main()

        assert exc_info.value.code == 1

        captured = capsys.readouterr()
        assert "Must provide either" in captured.err

    def test_cli_verbose_output(self, tmp_path, monkeypatch, capsys):
        """Test CLI verbose mode."""
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("LO")
        paragraph.add_run("AN")

        input_path = tmp_path / "test.docx"
        doc.save(input_path)

        monkeypatch.setattr(sys, "argv", ["worddoc-refresh", str(input_path), "-p", "LOAN", "-v"])

        main()

        captured = capsys.readouterr()
        assert "Placeholders to consolidate:" in captured.out
        assert "LOAN" in captured.out
        assert "Total merges performed:" in captured.out
