# Template validation pipeline (Excel read, validate, consolidate)

Small Python examples showing how to process many Excel workbooks (for example, one per country)
into one validated dataset. The idea mirrors dynamic-template data collection: every submission is
read, checked against rules, and consolidated, and every problem is logged.

## Quick start (simple version)

`simple_excel_check.py` is a single file of about 40 lines.

```bash
pip install pandas openpyxl
python simple_excel_check.py
```

On the first run it creates a `submissions/` folder with 3 small sample workbooks (one has a wrong
total, one has a blank cell). To use your own files, put `.xlsx` workbooks with an `Enrolment` sheet
(columns `Year`, `Total`, `Male`, `Female`) in `submissions/`.

What it does:
1. Reads every `.xlsx` file in `submissions/`.
2. Checks for blank cells, and that `Total = Male + Female`.
3. Combines all files into one table.

Outputs:
- `combined_data.csv`: all rows from all files, with a `Country` column
- `problems.csv`: one line per problem found, with the file name and Excel row number

## More complete version

`process_submissions.py` extends the same idea:
- checks required sheets and columns, and handles corrupt files without stopping
- more rules: valid years, non-negative values, enrolment-to-population plausibility
- outputs `consolidated_enrolment.csv`, `validation_log.csv` and `country_status.csv` (PASS / REVIEW / FAIL)

```bash
python make_sample_data.py          # creates 6 mock workbooks with deliberate errors
python process_submissions.py --input submissions --output outputs
```

## Notes
- All sample data is simulated. The workbook layout is simplified, not a real survey template.
- New validation rules can be added as small, separate checks without changing the reading or
  combining code.
- Possible next steps: age-cohort consistency checks, recalculating indicators, and a Streamlit or
  Shiny front end so non-programmers can upload workbooks and download the problem log.
