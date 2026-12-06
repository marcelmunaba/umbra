<h1>
  <img alt="umbra" src="assets/logo/umbra-wordmark-dark.svg" width="200">
</h1>

Ask your Excel portfolio tracker questions in plain language. Runs fully offline with a local model, and your data never leaves your machine.

> **Status: early work in progress.** The importer and the five read-only tools are in place. The chat loop (Ollama) is next.

## How it works

1. A `mapping.yaml` describes where each piece of data lives in your workbook: which sheet, which block, which columns.
2. `umbra import` reads the workbook through that mapping into a local SQLite database (`~/.umbra/portfolio.db`). The import stops with a clear message, and leaves the previous data unchanged, if anything looks wrong: a spreadsheet error in a mapped cell, a formula with no saved value, a missing month, or a check cell that doesn't match.
3. Five read-only tools (`get_total`, `compare_periods`, `get_positions`, `get_price`, `get_income`) compute every number. A local model will only pick tools and explain their results.

umbra makes no network calls of its own: no telemetry, no cloud model, no automatic updates.

## Try it with the sample workbook

```bash
uv sync
uv run umbra sample samples
uv run umbra --db /tmp/umbra-sample.db import samples/sample_tracker.xlsx -m samples/sample_mapping.yaml
uv run umbra --db /tmp/umbra-sample.db tool get_total
uv run umbra --db /tmp/umbra-sample.db tool compare_periods from_month=2025-01 currency=USD
```

The sample is synthetic. `samples/sample_mapping.yaml` documents the mapping format.

## Your own tracker

Write a mapping for your workbook (see the sample), save it as `~/.umbra/mapping.yaml`, and run:

```bash
uv run umbra import /path/to/tracker.xlsx
```

Import a file that was last saved by Excel, so formulas have their calculated values. Your workbook, mapping and database stay out of git: `.gitignore` excludes spreadsheets outside `samples/`, `*.db` and `mapping.yaml`.

## Development

```bash
uv run pytest
```
