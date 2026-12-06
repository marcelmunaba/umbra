<h1>
  <img alt="umbra" src="assets/logo/umbra-wordmark-dark.svg" width="200">
</h1>

An AI-powered assistant for your Excel portfolio tracker. Ask questions in plain language and get answers and analysis from a local LLM (via [Ollama](https://ollama.com)): it runs fully offline, and your data never leaves your machine.

![The umbra dashboard with the chat beside it, showing the synthetic sample portfolio](docs/dashboard.png)

<sub>Screenshot with the synthetic sample workbook.</sub>

> **Status: early work in progress.** Importer, tools, chat (Ollama) and `umbra init` work; packaging for release is next.

## How it works

1. A `mapping.yaml` describes where each piece of data lives in your workbook: which sheet, which block, which columns.
2. `umbra import` reads the workbook through that mapping into a local SQLite database (`~/.umbra/portfolio.db`). The import stops with a clear message, and leaves the previous data unchanged, if anything looks wrong: a spreadsheet error in a mapped cell, a formula with no saved value, a missing month, or a check cell that doesn't match.
3. Five read-only tools (`get_total`, `compare_periods`, `get_positions`, `get_price`, `get_income`) compute every number. The local model picks the tools, then explains and analyses their results: allocation, concentration, currency exposure, trends.

umbra currently works with [Ollama](https://ollama.com) only. Support for other local runtimes (LM Studio, llama.cpp's server, LocalAI and similar) is planned.

**Performance depends on the local model you run.** How well umbra understands a question, how good its analysis is, and how fast it answers all come down to the model and your computer. Small models work and are quick, but larger ones phrase answers better, handle vaguer questions and give sharper analysis, at the cost of speed and memory. The numbers themselves don't depend on the model: the tools compute them. `umbra doctor` runs ten test questions so you can compare models on your machine.

umbra makes no network calls of its own: no telemetry, no cloud model, no automatic updates.

## Try it with the sample workbook

```bash
uv sync
uv run umbra sample samples
uv run umbra --db /tmp/umbra-sample.db import samples/sample_tracker.xlsx -m samples/sample_mapping.yaml
uv run umbra --db /tmp/umbra-sample.db tool get_total
uv run umbra --db /tmp/umbra-sample.db tool compare_periods from_month=2025-01 currency=USD
```

The samples are synthetic: a wide tracker with a hand-written mapping, one where a single total formula adds up the accounts, and a long one (one row per month and account).

## Your own tracker

Let umbra draft the mapping, then import:

```bash
uv run umbra init /path/to/tracker.xlsx
uv run umbra import /path/to/tracker.xlsx
uv run umbra chat
```

`init` finds the monthly blocks, follows your total's formulas down to the cells that feed it (so sub-totals are never counted twice), drafts `~/.umbra/mapping.yaml`, test-imports it and compares the result with your total month by month. It never replaces an existing mapping unless you pass `--force`; it writes `mapping.draft.yaml` instead.

- `--classify llm` (default): the local model reads the draft and names the accounts and groups (e.g. the same bank titled differently in two years). It never decides which cells count, and labels that don't import are retried, then dropped. If Ollama isn't running, `init` falls back to `none`.
- `--classify none`: account names come from headers and titles. No model needed.
- `--total 'Summary!B'`: the column holding your total, if umbra picks the wrong one.

Review the draft; `samples/sample_mapping.yaml` documents every option.

Import a file that was last saved by Excel, so formulas have their calculated values. Your workbook, mapping and database stay out of git: `.gitignore` excludes spreadsheets outside `samples/`, `*.db` and `mapping.yaml`.

### Dashboard and chat in your browser (optional)

```bash
uv run umbra serve
```

This opens `http://localhost:8765` with your total, the change since last month and this year, net worth over time, allocation by group, currency exposure, an accounts table, and the chat beside it. Click a bar or an account to ask about it. The year buttons at the top show the dashboard as of the end of a past year. **Re-import** reads the workbook again.

**Upload** takes a workbook (.xlsx) from your computer and stores a copy in `~/.umbra/workbooks/`. If you already have a mapping, it asks whether this is a newer version of the same tracker (read with your mapping) or a different tracker. For a new tracker it does what `umbra init` does: drafts a mapping, checks it against the workbook's own total, and imports it. Your previous mapping is kept as `mapping.backup-<date>.yaml`. If the workbook has more than one total, you can pick which one to trace.

![Uploading a workbook: same tracker or a different one](docs/upload.png)

The page is served only to this computer and loads nothing from the internet; everything it can do, the CLI can do too.

### Exchange rates

Rates are optional. Without them, umbra answers in each account's own currency and says so when a conversion isn't possible. To add rates, umbra looks in this order, and each step only fills months still missing:

1. Rate tables you map in `mapping.yaml`.
2. A sheet in the workbook named `Rates`, `FX` or `Exchange Rates` (if not already mapped).
3. `rates.csv` next to your mapping.

A rates table is either long (`month, from, to, rate`) or wide (a month column, then columns like `USD/EUR`, meaning 1 USD in EUR). To list the rates you're missing:

```bash
uv run umbra rates-template
```

This writes `~/.umbra/rates.csv` with the missing months; fill in the `rate` column and import again. Answers that convert currencies list the rates they used and where each came from.

## Development

```bash
uv run pytest
```
