# Formula validation

`formula_check.py` is the static check. Its docstring lists the error types, the exit codes, and what it does not check. Do not re-implement that list by hand, and do not declare PASS from a visual scan.

```bash
python3 SKILL_DIR/scripts/formula_check.py file.xlsx
python3 SKILL_DIR/scripts/libreoffice_recalc.py file.xlsx /tmp/recalc.xlsx
python3 SKILL_DIR/scripts/formula_check.py /tmp/recalc.xlsx
```

LibreOffice is already installed here (`soffice`). If `soffice` is actually missing, say so and stop. Do not install it.

Do not open a workbook with `data_only=True` and save it. That replaces formulas with cached values.

## Fixes that are mechanical

| Error | Fix |
|---|---|
| `#NAME?` | Correct a misspelled function, then re-run `formula_check.py` |
| `#REF!` | Point the formula at a sheet and cell that exist. Do not delete the sheet to hide the error |
| `#DIV/0!` | Guard the denominator. Do not replace the formula with a typed number |
| `#VALUE!` / `#N/A` / `#NULL!` / `#NUM!` | Fix the operand or the lookup. If the right business value is unclear, stop and ask |

A fix that chooses a business rule is not mechanical. Ask the user. Auto-wrapping every error in `IFERROR(..., "-")` hides the broken reference; do that only when the user asked for a dash on failure.
