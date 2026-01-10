#!/usr/bin/env python3
"""
Claude Code Hook: CSV Schema Validation

This hook runs before code modifications to ensure CSV files
have a clear, well-defined schema.

Installation:
    1. Place this file in .claude/csv_validation_hook.py
    2. Configure in Claude Code settings to run before edits

Hook will:
    - Detect CSV files in the project
    - Validate their schema
    - Block code modifications if schema is unclear
    - Provide clear feedback on what needs to be fixed
"""

import sys
import os
from pathlib import Path

# Add parent directory to path to import validator
sys.path.insert(0, str(Path(__file__).parent.parent))

from csv_schema_validator import CSVSchemaValidator


def find_csv_files(directory: str = ".") -> list:
    """Find all CSV files in the project directory"""
    csv_files = []
    for path in Path(directory).rglob("*.csv"):
        # Skip hidden directories and common exclude patterns
        if not any(part.startswith('.') for part in path.parts):
            if 'node_modules' not in path.parts and 'venv' not in path.parts:
                csv_files.append(str(path))
    return csv_files


def validate_project_csvs(strict_mode: bool = True) -> bool:
    """
    Validate all CSV files in the project.

    Returns:
        True if all CSVs are valid, False otherwise
    """
    csv_files = find_csv_files()

    if not csv_files:
        print("ℹ️  No CSV files found in project. Validation skipped.")
        return True

    print(f"\n{'='*70}")
    print(f"CSV SCHEMA VALIDATION HOOK")
    print(f"{'='*70}")
    print(f"\nFound {len(csv_files)} CSV file(s) to validate:")
    for csv_file in csv_files:
        print(f"  - {csv_file}")
    print()

    validator = CSVSchemaValidator(strict_mode=strict_mode)
    all_valid = True
    results = {}

    for csv_file in csv_files:
        print(f"\nValidating: {csv_file}")
        print("-" * 70)

        result = validator.validate(csv_file)
        results[csv_file] = result

        if result.is_valid:
            print("✓ VALID")
        else:
            print("✗ INVALID")
            all_valid = False

        # Show errors immediately
        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  • {error}")

        if result.warnings:
            print("\nWarnings:")
            for warning in result.warnings:
                print(f"  • {warning}")

    # Print summary
    print(f"\n{'='*70}")
    print("VALIDATION SUMMARY")
    print(f"{'='*70}")

    valid_count = sum(1 for r in results.values() if r.is_valid)
    invalid_count = len(results) - valid_count

    print(f"\nTotal CSV files: {len(results)}")
    print(f"✓ Valid: {valid_count}")
    print(f"✗ Invalid: {invalid_count}")

    if all_valid:
        print("\n✓ All CSV schemas are valid.")
        print("Code modifications can proceed.")
    else:
        print("\n✗ CSV schema validation FAILED.")
        print("Code modifications are BLOCKED until CSV schemas are fixed.")
        print("\nTo fix:")
        print("1. Review the errors listed above")
        print("2. Update CSV files to address all errors")
        print("3. Re-run validation: python csv_schema_validator.py <file.csv>")
        print("4. Once all CSVs are valid, retry your code changes")

    print(f"\n{'='*70}\n")

    return all_valid


def main():
    """Main hook entry point"""
    # Get hook configuration from environment
    strict_mode = os.getenv("CSV_VALIDATION_STRICT", "true").lower() == "true"

    # Run validation
    is_valid = validate_project_csvs(strict_mode=strict_mode)

    # Exit with appropriate code
    # Exit code 0 = allow changes
    # Exit code 1 = block changes
    sys.exit(0 if is_valid else 1)


if __name__ == "__main__":
    main()
