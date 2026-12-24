# Workpaper Filler (`workpaper-filler`)

[中文说明](README.md) · **English** · [Live Demo](https://lee2277-t.github.io/workpaper-filler/) · [Release v0.9.2](https://github.com/Lee2277-t/workpaper-filler/releases/tag/v0.9.2)

Offline single-page HTML tool that aggregates **journal entries by counterparty** and fills them into empty detail rows of audit workpaper templates — **without altering a single formula**.

![Workpaper Filler UI](docs/preview.png)

## 3-Step Demo

![Built-in sample demo](docs/demo.gif)

## Toolkit Roles

- **Browser / single-page interactive filling** → **this repo (`workpaper-filler`)**
- **Batch CLI filling (Word & Excel, 130 2024 templates, config drafting)** → [workpaper-quickfill](https://github.com/Lee2277-t/workpaper-quickfill) (`v0.2.0`)
- **Offline verification gate (formulas, VBA, errors, `SUM`, tie-outs, EQ scans)** → [workpaper-verifier](https://github.com/Lee2277-t/workpaper-verifier) (`v1.1.0`)

## Modes

- **Browser mode**: Double-click `index.html` offline with zero uploads (best when templates already have enough blank rows).
- **Excel Fidelity Mode (`Start-Excel-Mode.cmd`, Windows + desktop Excel)**: Writes onto template copies via Excel COM, inserts rows when needed while preserving formulas/styles/VBA, supports batch ZIP exports using the new **`/excel/fill-batch`** endpoint (with 404 fallback to sequential `/excel/fill`), and includes AR/P&L specialized workflows.

## Tests

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File test\run-all.ps1
```

7 test suites, 475 assertions.

## License

[MIT](LICENSE) © 2026 LeeConstantine
