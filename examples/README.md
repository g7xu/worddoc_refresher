# Examples

This directory contains example usage of the worddoc-refresher tool.

## Example Placeholder File

The `placeholders.json` file shows the expected format for placeholder definitions. You can use either:

### Format 1: Simple List
```json
[
  "PLACEHOLDER1",
  "PLACEHOLDER2",
  "PLACEHOLDER3"
]
```

### Format 2: Dictionary (keys are used as placeholders)
```json
{
  "PLACEHOLDER1": "value1",
  "PLACEHOLDER2": "value2",
  "PLACEHOLDER3": "value3"
}
```

## Usage Examples

### Using Command Line Arguments
```bash
# Single placeholder
pixi run refresh input.docx -p LOAN

# Multiple placeholders
pixi run refresh input.docx -p LOAN LOANMT BORROWER

# With verbose output
pixi run refresh input.docx -p LOAN BORROWER -v
```

### Using Placeholder File
```bash
# Using the example file
pixi run refresh input.docx -f examples/placeholders.json

# With custom output path
pixi run refresh input.docx -f examples/placeholders.json -o output.docx
```

## Creating Test Documents

If you need to create test documents with fragmented placeholders for testing, you can manually create them by:

1. Open a Word document
2. Type a placeholder like `LOANMT`
3. Select part of it (e.g., `LOAN`) and apply formatting (bold, italic, etc.)
4. This often causes Word to split the text into multiple runs
5. Save the document

Alternatively, copy-paste text from different sources which often creates multiple runs.

