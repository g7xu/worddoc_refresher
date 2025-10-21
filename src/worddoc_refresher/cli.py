"""Command-line interface for worddoc-refresher."""

import argparse
import json
import sys
from pathlib import Path
from typing import List

from .core import refresh_document


def load_placeholders_from_file(file_path: str) -> List[str]:
    """
    Load placeholders from a JSON file.

    Supports two formats:
    1. Simple list: ["PLACEHOLDER1", "PLACEHOLDER2"]
    2. Dictionary (keys are placeholders): {"PLACEHOLDER1": "value", ...}

    Args:
        file_path: Path to JSON file

    Returns:
        List of placeholder strings

    Raises:
        FileNotFoundError: If file doesn't exist
        ValueError: If JSON format is invalid
    """
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if isinstance(data, list):
            return data
        elif isinstance(data, dict):
            return list(data.keys())
        else:
            raise ValueError(
                f"Invalid JSON format. Expected list or dict, got {type(data).__name__}"
            )
    except json.JSONDecodeError as e:
        raise ValueError(f"Invalid JSON file: {e}")


def main():
    """Main entry point for the CLI."""
    parser = argparse.ArgumentParser(
        description="Consolidate fragmented placeholders in Word documents",
        epilog="""
Examples:
  %(prog)s input.docx -p LOAN LOANMT LR1_BORROWER_NAME
  %(prog)s input.docx -f placeholders.json
  %(prog)s input.docx -p LOAN LOANMT -v
        """,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    parser.add_argument("input", type=str, help="Path to input .docx file")

    parser.add_argument(
        "-p",
        "--placeholders",
        type=str,
        nargs="+",
        help="Space-separated list of placeholder strings to consolidate",
    )

    parser.add_argument(
        "-f",
        "--placeholders-file",
        type=str,
        help='JSON file containing list of placeholders (format: ["PLACEHOLDER1", ...])',
    )

    parser.add_argument(
        "-o",
        "--output",
        type=str,
        help="Path to output .docx file (default: <input>_refreshed.docx)",
    )

    parser.add_argument("-v", "--verbose", action="store_true", help="Print detailed statistics")

    args = parser.parse_args()

    # Validate input file
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Error: Input file '{input_path}' not found", file=sys.stderr)
        sys.exit(1)

    if not input_path.suffix.lower() == ".docx":
        print(f"Error: Input file must be a .docx file", file=sys.stderr)
        sys.exit(1)

    # Determine output path
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.parent / f"{input_path.stem}_refreshed.docx"

    # Get placeholders
    placeholders: List[str] = []

    if args.placeholders and args.placeholders_file:
        print("Error: Cannot use both --placeholders and --placeholders-file", file=sys.stderr)
        sys.exit(1)

    if args.placeholders:
        placeholders = args.placeholders
    elif args.placeholders_file:
        try:
            placeholders = load_placeholders_from_file(args.placeholders_file)
        except FileNotFoundError:
            print(f"Error: Placeholders file '{args.placeholders_file}' not found", file=sys.stderr)
            sys.exit(1)
        except ValueError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        print("Error: Must provide either --placeholders or --placeholders-file", file=sys.stderr)
        parser.print_help()
        sys.exit(1)

    if not placeholders:
        print("Error: Placeholder list is empty", file=sys.stderr)
        sys.exit(1)

    # Process document
    print(f"Processing: {input_path}")
    print(f"Looking for {len(placeholders)} placeholder(s)")

    if args.verbose:
        print(f"\nPlaceholders to consolidate:")
        for i, placeholder in enumerate(sorted(placeholders, key=len, reverse=True), 1):
            print(f"  {i}. {placeholder}")
        print()

    try:
        stats = refresh_document(str(input_path), str(output_path), placeholders)

        print(f"\n✓ Success! Saved to: {output_path}")

        # Print statistics
        if stats["total_merges"] > 0:
            print(f"\nSummary:")
            print(f"  Total merges performed: {stats['total_merges']}")
            print(f"  Paragraphs affected: {stats['paragraphs_with_merges']}")
            print(f"  Tables affected: {stats['tables_with_merges']}")
            if stats["headers_processed"] > 0:
                print(f"  Headers processed: {stats['headers_processed']}")
            if stats["footers_processed"] > 0:
                print(f"  Footers processed: {stats['footers_processed']}")
        else:
            print("\nNo fragmented placeholders found. Document unchanged.")

    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"Error processing document: {e}", file=sys.stderr)
        if args.verbose:
            import traceback

            traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
