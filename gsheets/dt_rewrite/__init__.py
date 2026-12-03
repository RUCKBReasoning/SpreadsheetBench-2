"""Rewrite Excel Data Tables ({=TABLE()}) as ordinary formulas in an xlsx copy, so Google Sheets computes them natively.

    uv run python -m gsheets.dt_rewrite.prepare --out WORKROOT FILE.xlsx   # WORKROOT/<stem>/{original.xlsx, brief.json}
    uv run python -m gsheets.dt_rewrite.perturb WORKDIR                    # WORKDIR/perturb.json
    (write WORKDIR/rewrite.json from brief.json using the schema in gsheets.dt_rewrite.apply)
    uv run python -m gsheets.dt_rewrite.check WORKDIR [--engine auto]      # apply → rewritten.xlsx, check → check.json
    uv run python -m gsheets.dt_rewrite.report WORKROOT                    # WORKROOT/report.{md,json}

A work folder is ready when check.json has "pass": true; rewritten.xlsx then replaces the workbook in the pipeline.
"""
