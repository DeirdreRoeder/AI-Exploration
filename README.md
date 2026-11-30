# AUTO severity dashboard

Build a standalone HTML dashboard from a monthly Excel extract. The source code
and template contain no claim data; generated HTML includes individual incurred
amounts and policy years, so treat it as confidential even though claim
identifiers are not included. Do not upload the input or output to GitHub or
share the output with unauthorized recipients. The `.gitignore` excludes common
input and output formats, but it is not a security control; inspect files before
sharing or staging them.

## Setup

Use Python 3.9 or newer. From this directory in PowerShell, install the Excel
reader into your approved Python environment:

```powershell
python -m pip install -r requirements.txt
```

If `python` is not on your PowerShell PATH, replace `python` in these commands
with the call operator and your interpreter path, for example
`& "C:\ProgramData\anaconda3\python.exe"`. The selected interpreter on the
machine used to develop this project had `openpyxl` installed already.

## Monthly update

Save the monthly workbook, then provide its path and exact worksheet name. For
example:

```powershell
python .\build_dashboard.py "T:\path\to\non-zero 2026-11.xlsx" --sheet "non-zero 2026-11" --output ".\output\auto_dashboard_2026-11.html"
```

Open the resulting HTML in a browser with JavaScript enabled. It is a static
snapshot; rerun the command for each new month. An existing output is protected:
choose a new filename, or add `--force` to replace it. The program fails rather
than replace the workbook or project source. Ranges, descriptions and accounting
periods are regenerated from the data.

## Data and methods

The first row must contain these column names:
`SUBLN_CD`, `AO_UNL_INC_AMT`, `AO_UNL_PD_AMT`, `RE_TRTY_YR`, `OCC_YR`,
`CLM_STS`, `AMTH`, and `AYR`. Header matching is case-insensitive. AUTO means
`SUBLN_CD = AUT`. Incurred uses rows with positive incurred loss; paid uses rows
with `CLM_STS = C` and positive paid loss. Each input row is one observation;
there is no deduplication. Non-positive losses are excluded and negative amounts
are reported. An empty population, missing required values or columns, or
multiple accounting periods among AUTO rows stops the build. Numeric years must
be integers between 1800 and 2200. Formula cells must have cached values;
save and recalculate the workbook in Excel before use.

Five-year bands pool claims in years ending in 1 through 5 and 6 through 0.
Partially selected bands use only selected years. Percentiles use linear
interpolation at index `(n-1)*p`. Box whiskers are minimum and maximum, not
1.5-IQR whiskers; individual incurred claims are shown on a linear scale. The
dashboard includes annual counts and mean/median, distributions, and weighted
or unweighted linear and log-linear trend fits. See its Methods and limitations
section before interpreting or sharing results.

## Tests

```powershell
python -m unittest -v
```
