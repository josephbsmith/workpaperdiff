# WorkpaperDiff

Compare two `.xlsx` workpapers and produce one self-contained HTML review report focused on accounting
logic rather than raw cell noise.

```sh
python3 workpaperdiff.py prior.xlsx current.xlsx --out review.html
```

The dependency-free parser reads the XLSX XML directly and flags formula changes, formulas replaced by
hardcodes, changed hardcodes, unchanged date cells, external/prior-workbook links, named-control changes,
newly populated rows, and presentation-only style changes. It does not recalculate formulas; Excel's
calculation engine remains authoritative for evaluated results.

[See the project page and sample report.](https://josephbsmith.com/workpaperdiff)

## Check

```sh
python3 test_workpaperdiff.py
```

MIT licensed.
