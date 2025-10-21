# Word Document Refresher

A CLI tool that consolidates fragmented placeholders in Microsoft Word documents, making them compatible with simple `text.replace()` operations used by LLMs and copilot agents.

## The Problem

When working with Microsoft Word documents, text placeholders (like `LOAN`, `BORROWER`, `LR1_YEAR1`) often get split across multiple "runs" in the underlying OOXML structure. This happens when:

- Text is formatted differently within the placeholder
- Text is copied from different sources
- Document is edited multiple times
- Track changes are enabled

When a placeholder like `LOANMT` is split across runs like `["LO", "AN", "MT"]`, simple text replacement operations fail:

```python
# This won't work if "LOANMT" is fragmented
text.replace("LOANMT", "actual_value")
```

This is particularly problematic for LLM-based agents (like Microsoft Copilot Studio) that can only use basic string replacement functions.

## The Solution

This tool scans Word documents and **selectively merges** only the runs that contain fragmented placeholders, while preserving all other formatting in the document.

### Key Features

- ✅ Selectively merges only fragmented placeholders
- ✅ Preserves document formatting
- ✅ Processes body, tables, headers, and footers
- ✅ Handles nested tables
- ✅ Handles overlapping placeholder names (e.g., `LOAN` vs `LOANMT`)
- ✅ Simple CLI interface
- ✅ Can use placeholder lists or JSON files

## Installation

### Using Pixi (Recommended)

1. Install [pixi](https://pixi.sh/) if you haven't already
2. Clone this repository
3. Install dependencies:

```bash
pixi install
```

### Using pip

```bash
pip install -e .
```

## Usage

### Quick Start

```bash
# Using pixi
pixi run refresh input.docx -p LOAN BORROWER LOANMT

# Using installed package
worddoc-refresh input.docx -p LOAN BORROWER LOANMT
```

### Command Line Options

```bash
worddoc-refresh INPUT_FILE [OPTIONS]

Arguments:
  INPUT_FILE              Path to input .docx file

Options:
  -p, --placeholders      Space-separated list of placeholder strings
  -f, --placeholders-file Path to JSON file with placeholders
  -o, --output           Custom output path (default: <input>_refreshed.docx)
  -v, --verbose          Show detailed output
  -h, --help             Show help message
```

### Using a Placeholder File

Create a JSON file with your placeholders:

```json
[
  "LOAN",
  "LOANMT",
  "BORROWER",
  "LR1_YEAR1",
  "LR1_YEAR2"
]
```

Or use a dictionary format (keys are used as placeholders):

```json
{
  "LOAN": "$100,000",
  "BORROWER": "John Doe",
  "LOANMT": "$50,000"
}
```

Then run:

```bash
pixi run refresh input.docx -f placeholders.json
```

### Examples

```bash
# Process a document with specific placeholders
pixi run refresh template.docx -p LOAN BORROWER

# Use a placeholder file
pixi run refresh template.docx -f examples/placeholders.json

# Specify custom output location
pixi run refresh template.docx -p LOAN -o output/fixed_template.docx

# Verbose mode for detailed statistics
pixi run refresh template.docx -f placeholders.json -v
```

## How It Works

1. **Scans the document**: Reads all paragraphs, tables, headers, and footers
2. **Maps runs to characters**: Builds a character-to-run mapping for each paragraph
3. **Finds fragmented placeholders**: Identifies placeholders split across multiple runs
4. **Selectively merges**: Consolidates only the runs containing fragmented placeholders
5. **Preserves formatting**: Keeps formatting from the first run of each placeholder
6. **Saves output**: Creates a new document with `_refreshed` suffix

### Algorithm Details

- Placeholders are sorted by length (longest first) to handle overlaps like `LOAN` vs `LOANMT`
- Only runs that fragment a placeholder are merged
- All other runs remain untouched to preserve document formatting
- Formatting (bold, italic, underline, font, color) is copied from the first run

## Development

### Running Tests

```bash
# Run all tests
pixi run test

# Run with coverage
pixi run test-cov

# Run specific test file
pixi run -e dev pytest tests/test_core.py -v
```

### Code Quality

```bash
# Format code
pixi run format

# Check formatting
pixi run format-check

# Run linter
pixi run lint
```

### Project Structure

```
worddoc_refresher/
├── src/
│   └── worddoc_refresher/
│       ├── __init__.py       # Package exports
│       ├── core.py           # Core merge logic
│       ├── cli.py            # CLI interface
│       └── utils.py          # Helper functions
├── tests/
│   ├── test_core.py          # Core functionality tests
│   └── test_cli.py           # CLI integration tests
├── examples/
│   ├── placeholders.json     # Example placeholder file
│   └── README.md             # Usage examples
├── pixi.toml                 # Pixi configuration
├── pyproject.toml            # Python package metadata
└── README.md                 # This file
```

## Future Plans

This is designed as a backend tool that can be integrated into a web application. Future enhancements:

- Web UI for drag-and-drop document processing
- REST API for programmatic access
- Batch processing for multiple documents
- Real-time preview of detected fragments
- Support for more placeholder patterns (e.g., `{{variable}}`, `[variable]`)

## Troubleshooting

### "No fragmented placeholders found"

This means all your placeholders are already in single runs. The document is ready to use with `text.replace()`.

### "Placeholder not found in document"

Double-check that:
- Placeholder spelling matches exactly (case-sensitive)
- Placeholder exists in the document body, tables, or headers/footers
- Placeholder isn't in a text box or shape (not yet supported)

### Tests failing

Make sure you have the dev dependencies installed:

```bash
pixi install -e dev
```

## Contributing

Contributions are welcome! Please ensure:

1. All tests pass: `pixi run test`
2. Code is formatted: `pixi run format`
3. No linting errors: `pixi run lint`

## License

MIT License - feel free to use in your projects.

## Author

Created for AI Engineers working with copilot agents and document automation.

