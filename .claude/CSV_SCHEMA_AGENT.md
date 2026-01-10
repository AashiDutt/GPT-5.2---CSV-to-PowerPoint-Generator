# CSV Schema Validation Agent

## Overview

The CSV Schema Validation Agent ensures that all CSV files in the project have a clear, well-defined schema before allowing any code modifications. This prevents issues with unclear or malformed data that could lead to bugs or incorrect behavior.

## Purpose

This agent validates:
- CSV file structure and format
- Column naming conventions
- Data types and consistency
- Required columns (date/time or identifiers)
- Data quality (missing values, variance, etc.)

## How It Works

### 1. Pre-Edit Validation Hook

The agent runs automatically before code edits through the Claude Code hook system:

```bash
# The hook runs automatically when configured in Claude Code
.claude/csv_validation_hook.py
```

### 2. Manual Validation

You can also validate CSV files manually:

```bash
# Validate a specific CSV file
python csv_schema_validator.py kpis.csv

# Validate all CSVs in project
python .claude/csv_validation_hook.py
```

## Validation Rules

The agent enforces these rules:

### Critical (Must Pass):
1. ✓ File exists and is readable
2. ✓ At least 2 rows (header + data)
3. ✓ At least 2 columns
4. ✓ Unique, non-empty column names
5. ✓ Valid column names (letters, numbers, underscores, hyphens)
6. ✓ At least one date/time OR identifier column
7. ✓ No completely empty columns
8. ✓ Less than 80% missing data per column
9. ✓ No duplicate column names

### Warnings (Should Address):
1. ⚠ Columns with no variance (all same value)
2. ⚠ No numeric columns detected
3. ⚠ Unusual file extension

## Configuration

### Environment Variables

```bash
# Set strict mode (default: true)
export CSV_VALIDATION_STRICT=true

# Set to false for lenient validation (warnings only)
export CSV_VALIDATION_STRICT=false
```

### Strict Mode vs Lenient Mode

**Strict Mode** (recommended for production):
- Requires date/time or identifier columns
- Blocks edits if validation fails
- Enforces all critical rules

**Lenient Mode** (for development):
- Date/time columns are recommended but not required
- Shows warnings instead of errors
- Allows edits with warnings

## Example Usage

### Valid CSV Example

```csv
month,new_mrr,churned_mrr,total_mrr,customer_count
2025-04,5000,1000,45000,150
2025-05,7000,1200,50800,165
2025-06,6500,900,56400,180
```

This CSV is **valid** because:
- ✓ Has a date column (`month`)
- ✓ Has numeric columns for metrics
- ✓ Clear, consistent column names
- ✓ No missing data
- ✓ Good variance in values

### Invalid CSV Example

```csv
,,,,
data1,data2,data1,data3
100,200,300,400
```

This CSV is **invalid** because:
- ✗ Empty column names
- ✗ Duplicate column name (`data1`)
- ✗ No date/time or identifier column
- ✗ Generic column names lack meaning

## Integration with Claude Code

### Setup Instructions

1. **Install the validator:**
   ```bash
   # The validator is already in your project
   ls csv_schema_validator.py
   ```

2. **Configure Claude Code hook:**

   Add to your Claude Code settings (if using hooks):
   ```json
   {
     "hooks": {
       "pre_edit": ".claude/csv_validation_hook.py"
     }
   }
   ```

3. **Validate existing CSVs:**
   ```bash
   # Check all CSVs in project
   python .claude/csv_validation_hook.py

   # Or validate specific file
   python csv_schema_validator.py kpis.csv
   ```

### Agent Behavior

When you attempt to modify code:

1. **If CSV schemas are VALID:**
   ```
   ✓ All CSV schemas are valid.
   Code modifications can proceed.
   ```
   → Your code changes are allowed

2. **If CSV schemas are INVALID:**
   ```
   ✗ CSV schema validation FAILED.
   Code modifications are BLOCKED until CSV schemas are fixed.

   Errors:
     • Column names contain special characters
     • No date/time or identifier column found
     • Missing data exceeds 80% in column 'revenue'
   ```
   → Your code changes are rejected until you fix the CSV

## Fixing Validation Errors

### Error: No date/time or identifier column

**Solution:** Add a column with date/time information:
```csv
# Before
revenue,cost
1000,500

# After
month,revenue,cost
2025-01,1000,500
```

### Error: Duplicate column names

**Solution:** Rename columns to be unique:
```csv
# Before
date,value,value,total
2025-01,100,200,300

# After
date,value1,value2,total
2025-01,100,200,300
```

### Error: Column names contain special characters

**Solution:** Use only letters, numbers, underscores:
```csv
# Before
Date!,Revenue ($),Cost%
2025-01,1000,500

# After
date,revenue_usd,cost_pct
2025-01,1000,500
```

### Error: Columns with >80% missing data

**Solution:** Remove or populate the columns:
```csv
# Before (column3 is mostly empty)
date,revenue,column3
2025-01,1000,
2025-02,1100,
2025-03,1200,50

# After (removed or filled)
date,revenue
2025-01,1000
2025-02,1100
2025-03,1200
```

## Agent Commands

### Validate Single File
```bash
python csv_schema_validator.py <file.csv>
```

### Validate All Project CSVs
```bash
python .claude/csv_validation_hook.py
```

### Get Detailed Schema Report
```bash
python csv_schema_validator.py kpis.csv
# Shows full schema analysis with column types, statistics, and recommendations
```

## Benefits

1. **Prevents bugs:** Catches data issues before they cause code failures
2. **Ensures consistency:** Enforces naming and structure standards
3. **Saves time:** Validates data quality upfront instead of debugging later
4. **Clear feedback:** Provides actionable error messages and recommendations
5. **Flexible:** Works in both strict and lenient modes

## Testing

Test the validator with the included example files:

```bash
# Should pass
python csv_schema_validator.py kpis.csv

# Should pass
python csv_schema_validator.py makerspace_fun.csv

# Test hook on all CSVs
python .claude/csv_validation_hook.py
```

## Troubleshooting

### Hook not running?

1. Check hook is executable:
   ```bash
   chmod +x .claude/csv_validation_hook.py
   ```

2. Verify Python path:
   ```bash
   which python3
   # Update shebang in hook if needed
   ```

### False positives?

1. Use lenient mode:
   ```bash
   export CSV_VALIDATION_STRICT=false
   ```

2. Check validation rules match your use case

3. Review recommendations for improving CSV structure

## Support

For issues or questions:
1. Check validation error messages (they include fix instructions)
2. Review example CSVs in the project
3. Run validator with `-h` for help
4. Check this documentation

## Advanced Usage

### Python API

```python
from csv_schema_validator import CSVSchemaValidator

# Create validator
validator = CSVSchemaValidator(strict_mode=True)

# Validate file
result = validator.validate("data.csv")

# Check result
if result.is_valid:
    print("Schema is valid!")
    print(f"Schema: {result.schema}")
else:
    print("Validation failed!")
    for error in result.errors:
        print(f"  - {error}")

# Print formatted report
validator.print_report(result)
```

### Custom Validation Rules

Extend the validator for custom rules:

```python
class CustomCSVValidator(CSVSchemaValidator):
    def validate(self, csv_path: str):
        result = super().validate(csv_path)

        # Add custom validation
        # e.g., check for specific required columns
        required_cols = ['date', 'revenue', 'cost']
        # ... custom logic ...

        return result
```

## Version

- **Agent Version:** 1.0.0
- **Claude Code Compatibility:** All versions
- **Python Requirement:** 3.7+
- **Dependencies:** pandas, numpy

---

**Remember:** The agent's purpose is to ensure data quality and prevent issues. If validation fails, it's protecting you from potential bugs!
