# Solar Procurement Demo

Two documents list different power ratings for the same solar module. Which value should go into a comparison workbook?

This Python example flags the discrepancy and leaves the rating blank until a reviewer selects a source. It runs locally on [five fictional observations](examples/modules.csv). It needs no API keys or database.

## Try it

Use Python 3.12 or 3.13. From the repository directory, run the following commands on macOS or Linux.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python demo.py
```

Open **comparison.xlsx**. The **Comparison** sheet shows three rows.

| Supplier | Module | Condition | Power (Wp) | Status | Source |
| --- | --- | --- | ---: | --- | --- |
| Example A | DEMO-410 | NOCT | 308 | Single source | A-thermal |
| Example A | DEMO-410 | STC | | Needs review | A-addendum, A-sheet |
| Example B | DEMO-425 | STC | 425 | Agreed | B-addendum, B-sheet |

The **Evidence** sheet shows 410 Wp from A-sheet and 415 Wp from A-addendum. Both were measured under the same test condition (STC). The 308 Wp reading has a different condition (NOCT), so it stays on its own row.

To simulate a reviewer accepting the addendum, run

```sh
python demo.py --select A-addendum --output reviewed.xlsx
```

The disputed row now shows **415 Wp**, **Reviewed**, and **A-addendum**. Both observations are still in Evidence. The choice applies to this export only. A second run with the same output path replaces that workbook.

## How it works

- [demo.py](demo.py) groups readings by supplier, model, and condition. It compares positive numeric ratings in watts peak (Wp) using exact equality. Each source ID identifies one observation and must be unique.
- [workbook.py](workbook.py) escapes formula-like text and normalizes Excel archive metadata. Reordering the CSV rows produces the same workbook bytes in the same environment.
- [test_demo.py](test_demo.py) opens the resulting workbooks to check source selection, preserved evidence, input validation, and reproducibility.

To try a different synthetic dataset, copy the example header and pass `--input your-sample.csv`. This small example assumes consistent units and condition labels. It does not interpret PDFs, verify suppliers, or provide access controls for confidential material.

## Run the tests

```sh
python -m pip install pytest
python -m pytest -q
```

## License

[Apache License 2.0](LICENSE). See [NOTICE](NOTICE) for attribution.
