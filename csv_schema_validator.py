"""
CSV Schema Validation Agent for Claude Code

This agent validates CSV schema before allowing any code modifications.
It ensures that CSV files have a clear, well-defined structure before
proceeding with code changes.

Usage:
    python csv_schema_validator.py <csv_file_path>

Or import as a module:
    from csv_schema_validator import CSVSchemaValidator

    validator = CSVSchemaValidator()
    result = validator.validate("data.csv")
    if not result.is_valid:
        print(f"Validation failed: {result.errors}")
"""

import sys
import pandas as pd
import numpy as np
from dataclasses import dataclass
from typing import List, Dict, Optional, Set, Tuple
from pathlib import Path
import re


@dataclass
class ValidationResult:
    """Result of CSV schema validation"""
    is_valid: bool
    errors: List[str]
    warnings: List[str]
    schema: Optional[Dict[str, any]] = None
    recommendations: List[str] = None

    def __post_init__(self):
        if self.recommendations is None:
            self.recommendations = []


class CSVSchemaValidator:
    """
    Validates CSV files to ensure they have a clear, well-defined schema
    before allowing code modifications.

    Validation Rules:
    1. File must exist and be readable
    2. Must have at least 2 rows (header + data)
    3. Must have at least 2 columns
    4. Column names must be unique and non-empty
    5. Column names should be valid identifiers (no special chars except _)
    6. Must have at least one date/time column OR one identifier column
    7. Numeric columns should have consistent data types
    8. No completely empty columns
    9. Data should have reasonable variance (not all same values)
    10. Missing data should be < 80% per column
    """

    # Minimum requirements
    MIN_ROWS = 2
    MIN_COLUMNS = 2
    MAX_MISSING_PCT = 0.8
    MIN_UNIQUE_VALUES = 2

    # Column name patterns
    DATE_KEYWORDS = ['date', 'time', 'month', 'year', 'period', 'week', 'day', 'quarter']
    NUMERIC_KEYWORDS = ['amount', 'count', 'total', 'sum', 'avg', 'mean', 'revenue',
                       'cost', 'price', 'value', 'mrr', 'arr', 'metric', 'kpi']
    ID_KEYWORDS = ['id', 'key', 'index', 'identifier']

    def __init__(self, strict_mode: bool = True):
        """
        Initialize the validator.

        Args:
            strict_mode: If True, apply stricter validation rules
        """
        self.strict_mode = strict_mode

    def validate(self, csv_path: str) -> ValidationResult:
        """
        Validate a CSV file's schema.

        Args:
            csv_path: Path to the CSV file

        Returns:
            ValidationResult with validation status and details
        """
        errors = []
        warnings = []
        recommendations = []
        schema = {}

        # Check 1: File exists and is readable
        path = Path(csv_path)
        if not path.exists():
            errors.append(f"File does not exist: {csv_path}")
            return ValidationResult(False, errors, warnings, None, recommendations)

        if not path.is_file():
            errors.append(f"Path is not a file: {csv_path}")
            return ValidationResult(False, errors, warnings, None, recommendations)

        if path.suffix.lower() not in ['.csv', '.tsv', '.txt']:
            warnings.append(f"File extension '{path.suffix}' is unusual for CSV. Expected .csv")

        # Check 2: Load and parse CSV
        try:
            df = pd.read_csv(csv_path)
        except Exception as e:
            errors.append(f"Failed to read CSV: {str(e)}")
            return ValidationResult(False, errors, warnings, None, recommendations)

        # Check 3: Minimum rows
        if len(df) < self.MIN_ROWS:
            errors.append(f"CSV must have at least {self.MIN_ROWS} rows (got {len(df)})")

        # Check 4: Minimum columns
        if len(df.columns) < self.MIN_COLUMNS:
            errors.append(f"CSV must have at least {self.MIN_COLUMNS} columns (got {len(df.columns)})")

        # If basic structure fails, return early
        if errors:
            return ValidationResult(False, errors, warnings, None, recommendations)

        # Check 5: Column names validation
        column_errors = self._validate_column_names(df.columns.tolist())
        errors.extend(column_errors)

        # Check 6: Column types and content
        schema = self._analyze_schema(df)

        # Check 7: Date/time or identifier columns
        has_date_col = any(schema[col]['inferred_type'] == 'date' for col in schema)
        has_id_col = any(schema[col]['inferred_type'] == 'identifier' for col in schema)

        if not has_date_col and not has_id_col:
            if self.strict_mode:
                errors.append(
                    "CSV must have at least one date/time column or identifier column. "
                    "Date columns should contain keywords like: " + ", ".join(self.DATE_KEYWORDS)
                )
            else:
                warnings.append(
                    "No clear date/time or identifier column found. "
                    "Consider adding a column with date, time, or id in the name."
                )

        # Check 8: Numeric columns
        numeric_cols = [col for col, info in schema.items() if info['inferred_type'] == 'numeric']
        if not numeric_cols:
            warnings.append(
                "No numeric columns detected. CSV should typically have measurable metrics. "
                "Numeric columns should contain numbers for analysis."
            )

        # Check 9: Empty columns
        empty_cols = [col for col, info in schema.items() if info['non_null_count'] == 0]
        if empty_cols:
            errors.append(f"Completely empty columns found: {', '.join(empty_cols)}")

        # Check 10: High missing data
        high_missing = [
            col for col, info in schema.items()
            if info['missing_pct'] > self.MAX_MISSING_PCT
        ]
        if high_missing:
            errors.append(
                f"Columns with >80% missing data: {', '.join(high_missing)}. "
                "These columns provide little value and should be removed."
            )

        # Check 11: No variance columns (all same value)
        no_variance = [
            col for col, info in schema.items()
            if info['unique_count'] < self.MIN_UNIQUE_VALUES and info['non_null_count'] > 0
        ]
        if no_variance:
            warnings.append(
                f"Columns with no variance (all same value): {', '.join(no_variance)}. "
                "Consider removing or investigating these columns."
            )

        # Generate recommendations
        recommendations = self._generate_recommendations(df, schema)

        # Overall validation
        is_valid = len(errors) == 0

        return ValidationResult(
            is_valid=is_valid,
            errors=errors,
            warnings=warnings,
            schema=schema,
            recommendations=recommendations
        )

    def _validate_column_names(self, columns: List[str]) -> List[str]:
        """Validate column names for clarity and usability"""
        errors = []

        # Check for duplicate column names
        if len(columns) != len(set(columns)):
            duplicates = [col for col in columns if columns.count(col) > 1]
            errors.append(f"Duplicate column names found: {set(duplicates)}")

        # Check for empty column names
        if any(col is None or str(col).strip() == '' for col in columns):
            errors.append("Empty or null column names found. All columns must have names.")

        # Check for invalid characters
        invalid_cols = []
        for col in columns:
            col_str = str(col).strip()
            # Check if it's a valid Python identifier (relaxed: allows spaces and hyphens)
            if not re.match(r'^[a-zA-Z_][a-zA-Z0-9_\-\s]*$', col_str):
                invalid_cols.append(col_str)

        if invalid_cols:
            errors.append(
                f"Column names contain special characters: {invalid_cols}. "
                "Use only letters, numbers, underscores, hyphens, and spaces."
            )

        # Check for overly long column names
        long_cols = [col for col in columns if len(str(col)) > 50]
        if long_cols:
            errors.append(
                f"Column names are too long (>50 chars): {long_cols}. "
                "Use shorter, more concise names."
            )

        return errors

    def _analyze_schema(self, df: pd.DataFrame) -> Dict[str, Dict]:
        """Analyze each column and infer its type and characteristics"""
        schema = {}

        for col in df.columns:
            col_data = df[col]

            info = {
                'column_name': col,
                'dtype': str(col_data.dtype),
                'non_null_count': int(col_data.notna().sum()),
                'null_count': int(col_data.isna().sum()),
                'missing_pct': float(col_data.isna().sum() / len(col_data)),
                'unique_count': int(col_data.nunique()),
                'sample_values': col_data.dropna().head(3).tolist(),
            }

            # Infer semantic type
            info['inferred_type'] = self._infer_column_type(col, col_data)

            # Add type-specific stats
            if info['inferred_type'] == 'numeric':
                info['min'] = float(col_data.min()) if not col_data.isna().all() else None
                info['max'] = float(col_data.max()) if not col_data.isna().all() else None
                info['mean'] = float(col_data.mean()) if not col_data.isna().all() else None
                info['std'] = float(col_data.std()) if not col_data.isna().all() else None

            schema[col] = info

        return schema

    def _infer_column_type(self, col_name: str, col_data: pd.Series) -> str:
        """Infer the semantic type of a column"""
        col_lower = str(col_name).lower()

        # Check for date/time
        if any(kw in col_lower for kw in self.DATE_KEYWORDS):
            return 'date'

        # Check for identifier
        if any(kw in col_lower for kw in self.ID_KEYWORDS):
            return 'identifier'

        # Check if numeric
        if pd.api.types.is_numeric_dtype(col_data):
            return 'numeric'

        # Try to convert to numeric
        try:
            pd.to_numeric(col_data.dropna())
            return 'numeric'
        except (ValueError, TypeError):
            pass

        # Check if it looks like dates
        non_null = col_data.dropna()
        if len(non_null) > 0:
            try:
                pd.to_datetime(non_null.head(10))
                return 'date'
            except:
                pass

        # Check for categorical (low cardinality)
        if col_data.nunique() < len(col_data) * 0.5:
            return 'categorical'

        return 'text'

    def _generate_recommendations(self, df: pd.DataFrame, schema: Dict) -> List[str]:
        """Generate recommendations for improving the CSV schema"""
        recommendations = []

        # Recommend date columns
        date_cols = [col for col, info in schema.items() if info['inferred_type'] == 'date']
        if not date_cols:
            recommendations.append(
                "Consider adding a date/time column (e.g., 'date', 'month', 'period') "
                "for time-series analysis."
            )

        # Recommend numeric columns
        numeric_cols = [col for col, info in schema.items() if info['inferred_type'] == 'numeric']
        if len(numeric_cols) < 2:
            recommendations.append(
                "Consider adding more numeric columns for metrics and KPIs. "
                "Good examples: revenue, cost, count, growth_rate, etc."
            )

        # Recommend removing high-cardinality text columns
        high_card_text = [
            col for col, info in schema.items()
            if info['inferred_type'] == 'text' and info['unique_count'] > len(df) * 0.9
        ]
        if high_card_text:
            recommendations.append(
                f"High-cardinality text columns detected: {', '.join(high_card_text)}. "
                "These may not be useful for analysis and could be removed."
            )

        # Recommend consistent naming
        inconsistent_naming = self._check_naming_consistency(schema.keys())
        if inconsistent_naming:
            recommendations.append(
                "Column naming is inconsistent. Consider using a consistent naming convention "
                "(e.g., all lowercase with underscores: 'total_revenue' instead of 'TotalRevenue')."
            )

        return recommendations

    def _check_naming_consistency(self, columns: List[str]) -> bool:
        """Check if column naming is consistent"""
        if len(columns) < 2:
            return False

        has_snake_case = any('_' in str(col) for col in columns)
        has_camel_case = any(re.search(r'[a-z][A-Z]', str(col)) for col in columns)
        has_spaces = any(' ' in str(col) for col in columns)

        # If multiple conventions are mixed, it's inconsistent
        conventions = sum([has_snake_case, has_camel_case, has_spaces])
        return conventions > 1

    def print_report(self, result: ValidationResult) -> None:
        """Print a formatted validation report"""
        print("\n" + "="*70)
        print("CSV SCHEMA VALIDATION REPORT")
        print("="*70)

        if result.is_valid:
            print("\n✓ VALIDATION PASSED")
            print("\nThe CSV schema is clear and well-defined.")
            print("Code modifications can proceed.")
        else:
            print("\n✗ VALIDATION FAILED")
            print("\nThe CSV schema is unclear or invalid.")
            print("Code modifications are REJECTED until issues are resolved.")

        if result.errors:
            print("\n" + "-"*70)
            print("ERRORS (must be fixed):")
            print("-"*70)
            for i, error in enumerate(result.errors, 1):
                print(f"{i}. {error}")

        if result.warnings:
            print("\n" + "-"*70)
            print("WARNINGS (should be addressed):")
            print("-"*70)
            for i, warning in enumerate(result.warnings, 1):
                print(f"{i}. {warning}")

        if result.recommendations:
            print("\n" + "-"*70)
            print("RECOMMENDATIONS:")
            print("-"*70)
            for i, rec in enumerate(result.recommendations, 1):
                print(f"{i}. {rec}")

        if result.schema:
            print("\n" + "-"*70)
            print("SCHEMA ANALYSIS:")
            print("-"*70)
            for col, info in result.schema.items():
                print(f"\nColumn: {col}")
                print(f"  Type: {info['inferred_type']}")
                print(f"  Non-null: {info['non_null_count']} ({(1-info['missing_pct'])*100:.1f}%)")
                print(f"  Unique values: {info['unique_count']}")
                if info['sample_values']:
                    print(f"  Sample: {info['sample_values']}")

        print("\n" + "="*70)


def main():
    """Command-line interface for the validator"""
    if len(sys.argv) < 2:
        print("Usage: python csv_schema_validator.py <csv_file_path>")
        print("\nExample:")
        print("  python csv_schema_validator.py data/sales.csv")
        sys.exit(1)

    csv_path = sys.argv[1]

    validator = CSVSchemaValidator(strict_mode=True)
    result = validator.validate(csv_path)
    validator.print_report(result)

    # Exit with error code if validation failed
    sys.exit(0 if result.is_valid else 1)


if __name__ == "__main__":
    main()
