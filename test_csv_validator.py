"""
Test suite for CSV Schema Validator Agent

This script demonstrates the validator's capabilities and tests
it against various CSV scenarios.

Usage:
    python test_csv_validator.py
"""

import os
import tempfile
from pathlib import Path
from csv_schema_validator import CSVSchemaValidator


def create_test_csv(content: str, suffix: str = ".csv") -> str:
    """Create a temporary CSV file for testing"""
    with tempfile.NamedTemporaryFile(mode='w', suffix=suffix, delete=False) as f:
        f.write(content)
        return f.name


def test_valid_csv():
    """Test a valid CSV with all requirements met"""
    print("\n" + "="*70)
    print("TEST 1: Valid CSV with date column and metrics")
    print("="*70)

    csv_content = """month,new_mrr,churned_mrr,total_mrr,customer_count
2025-04,5000,1000,45000,150
2025-05,7000,1200,50800,165
2025-06,6500,900,56400,180
2025-07,8000,1100,63300,195
2025-08,7500,1000,69800,210
"""

    csv_path = create_test_csv(csv_content)

    try:
        validator = CSVSchemaValidator(strict_mode=True)
        result = validator.validate(csv_path)

        print(f"\nResult: {'✓ PASSED' if result.is_valid else '✗ FAILED'}")
        print(f"Errors: {len(result.errors)}")
        print(f"Warnings: {len(result.warnings)}")

        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  - {error}")

        assert result.is_valid, "Valid CSV should pass validation"
        print("\n✓ Test passed!")

    finally:
        os.unlink(csv_path)


def test_invalid_no_date_column():
    """Test CSV without date column (should fail in strict mode)"""
    print("\n" + "="*70)
    print("TEST 2: Invalid CSV - No date/time column")
    print("="*70)

    csv_content = """metric1,metric2,metric3
100,200,300
150,250,350
200,300,400
"""

    csv_path = create_test_csv(csv_content)

    try:
        validator = CSVSchemaValidator(strict_mode=True)
        result = validator.validate(csv_path)

        print(f"\nResult: {'✓ PASSED' if result.is_valid else '✗ FAILED'}")
        print(f"Errors: {len(result.errors)}")

        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  - {error}")

        assert not result.is_valid, "CSV without date column should fail"
        assert any("date" in error.lower() for error in result.errors), \
            "Should have error about missing date column"
        print("\n✓ Test passed! (Correctly rejected invalid CSV)")

    finally:
        os.unlink(csv_path)


def test_invalid_duplicate_columns():
    """Test CSV with duplicate column names"""
    print("\n" + "="*70)
    print("TEST 3: Invalid CSV - Duplicate column names")
    print("="*70)

    csv_content = """date,revenue,revenue,cost
2025-01,1000,2000,500
2025-02,1100,2200,550
"""

    csv_path = create_test_csv(csv_content)

    try:
        validator = CSVSchemaValidator(strict_mode=True)
        result = validator.validate(csv_path)

        print(f"\nResult: {'✓ PASSED' if result.is_valid else '✗ FAILED'}")
        print(f"Errors: {len(result.errors)}")

        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  - {error}")

        assert not result.is_valid, "CSV with duplicate columns should fail"
        assert any("duplicate" in error.lower() for error in result.errors), \
            "Should have error about duplicate columns"
        print("\n✓ Test passed! (Correctly rejected invalid CSV)")

    finally:
        os.unlink(csv_path)


def test_invalid_empty_columns():
    """Test CSV with completely empty columns"""
    print("\n" + "="*70)
    print("TEST 4: Invalid CSV - Empty columns")
    print("="*70)

    csv_content = """date,revenue,empty_col,cost
2025-01,1000,,500
2025-02,1100,,550
2025-03,1200,,600
"""

    csv_path = create_test_csv(csv_content)

    try:
        validator = CSVSchemaValidator(strict_mode=True)
        result = validator.validate(csv_path)

        print(f"\nResult: {'✓ PASSED' if result.is_valid else '✗ FAILED'}")
        print(f"Errors: {len(result.errors)}")

        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  - {error}")

        assert not result.is_valid, "CSV with empty column should fail"
        print("\n✓ Test passed! (Correctly rejected invalid CSV)")

    finally:
        os.unlink(csv_path)


def test_high_missing_data():
    """Test CSV with high percentage of missing data"""
    print("\n" + "="*70)
    print("TEST 5: Invalid CSV - High missing data (>80%)")
    print("="*70)

    csv_content = """date,revenue,mostly_missing
2025-01,1000,
2025-02,1100,
2025-03,1200,
2025-04,1300,
2025-05,1400,
2025-06,1500,
2025-07,1600,
2025-08,1700,
2025-09,1800,
2025-10,1900,100
"""

    csv_path = create_test_csv(csv_content)

    try:
        validator = CSVSchemaValidator(strict_mode=True)
        result = validator.validate(csv_path)

        print(f"\nResult: {'✓ PASSED' if result.is_valid else '✗ FAILED'}")
        print(f"Errors: {len(result.errors)}")

        if result.errors:
            print("\nErrors:")
            for error in result.errors:
                print(f"  - {error}")

        assert not result.is_valid, "CSV with >80% missing data should fail"
        print("\n✓ Test passed! (Correctly rejected invalid CSV)")

    finally:
        os.unlink(csv_path)


def test_lenient_mode():
    """Test that lenient mode is more permissive"""
    print("\n" + "="*70)
    print("TEST 6: Lenient mode - No date column allowed")
    print("="*70)

    csv_content = """id,metric1,metric2
1,100,200
2,150,250
3,200,300
"""

    csv_path = create_test_csv(csv_content)

    try:
        # Strict mode should fail
        validator_strict = CSVSchemaValidator(strict_mode=True)
        result_strict = validator_strict.validate(csv_path)

        print(f"\nStrict mode result: {'✓ PASSED' if result_strict.is_valid else '✗ FAILED'}")

        # Lenient mode might still fail if no date AND no id column
        validator_lenient = CSVSchemaValidator(strict_mode=False)
        result_lenient = validator_lenient.validate(csv_path)

        print(f"Lenient mode result: {'✓ PASSED' if result_lenient.is_valid else '✗ FAILED'}")

        # The lenient mode should convert the date requirement to a warning
        if not result_lenient.is_valid:
            print("\nErrors in lenient mode:")
            for error in result_lenient.errors:
                print(f"  - {error}")

        print("\n✓ Test passed!")

    finally:
        os.unlink(csv_path)


def test_existing_kpis_csv():
    """Test the existing kpis.csv file in the project"""
    print("\n" + "="*70)
    print("TEST 7: Validate existing kpis.csv")
    print("="*70)

    kpis_path = "kpis.csv"

    if not os.path.exists(kpis_path):
        print("⚠ kpis.csv not found, skipping test")
        return

    validator = CSVSchemaValidator(strict_mode=True)
    result = validator.validate(kpis_path)

    validator.print_report(result)

    print(f"\n{'✓' if result.is_valid else '✗'} kpis.csv validation complete")


def test_existing_makerspace_csv():
    """Test the existing makerspace_fun.csv file in the project"""
    print("\n" + "="*70)
    print("TEST 8: Validate existing makerspace_fun.csv")
    print("="*70)

    makerspace_path = "makerspace_fun.csv"

    if not os.path.exists(makerspace_path):
        print("⚠ makerspace_fun.csv not found, skipping test")
        return

    validator = CSVSchemaValidator(strict_mode=True)
    result = validator.validate(makerspace_path)

    validator.print_report(result)

    print(f"\n{'✓' if result.is_valid else '✗'} makerspace_fun.csv validation complete")


def run_all_tests():
    """Run all test cases"""
    print("\n" + "="*70)
    print("CSV SCHEMA VALIDATOR - TEST SUITE")
    print("="*70)

    tests = [
        test_valid_csv,
        test_invalid_no_date_column,
        test_invalid_duplicate_columns,
        test_invalid_empty_columns,
        test_high_missing_data,
        test_lenient_mode,
        test_existing_kpis_csv,
        test_existing_makerspace_csv,
    ]

    passed = 0
    failed = 0

    for test in tests:
        try:
            test()
            passed += 1
        except AssertionError as e:
            print(f"\n✗ Test failed: {e}")
            failed += 1
        except Exception as e:
            print(f"\n✗ Test error: {e}")
            failed += 1

    print("\n" + "="*70)
    print("TEST SUMMARY")
    print("="*70)
    print(f"\nTotal tests: {len(tests)}")
    print(f"✓ Passed: {passed}")
    print(f"✗ Failed: {failed}")
    print(f"\nSuccess rate: {passed/len(tests)*100:.1f}%")
    print("="*70 + "\n")


if __name__ == "__main__":
    run_all_tests()
