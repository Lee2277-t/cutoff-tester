# Cutoff Tester (`cutoff-tester`)

[中文说明](README.md) · **English** · [Live Demo](https://lee2277-t.github.io/cutoff-tester/) · [Releases](https://github.com/Lee2277-t/cutoff-tester/releases/latest)

Offline single-page HTML tool that splits shipping slips, invoices, or logistics logs around a balance-sheet cutoff date to generate a traceable **cutoff testing workpaper (`.xlsx`)** with original source row numbers preserved.

Runs 100% locally in your browser — no installation, no uploads.

![Cutoff Tester UI](docs/preview.png)

## 3-Step Demo

![Built-in sample demo](docs/demo.gif)

## How It Works

1. **Upload transaction log**: Requires a date column and an amount column (document number, counterparty, and description are carried through when present). Includes built-in synthetic sample data.
2. **Split around cutoff date**: Classifies records into current period, subsequent period, and near-cutoff window reproducibly.
3. **Export Excel workpaper**: Every output row retains its original source row number for easy trace-back.

> Helper tool only; it does not replace audit procedures or serve as audit evidence.

## Quick Start

Open **[online demo](https://lee2277-t.github.io/cutoff-tester/)**, or download the ZIP from [Releases](https://github.com/Lee2277-t/cutoff-tester/releases/latest) and double-click `index.html`.

## License

[MIT](LICENSE) © 2026 LeeConstantine
