# Consulting Charts

A Svelte 5 PowerPoint studio built on `@reductoai/pptx`, `@reductoai/pptx-editor`, `@reductoai/xlsx`, and `@reductoai/xlsx-editor`, with a library of consulting-style charts (waterfall, Marimekko, Sankey, Gantt, ...) and an embedded Excel datasheet.

## Chart library

Run `pnpm build:lib` to build the local ESM package in `out/lib`. Run `pnpm examples:lib` to create `out/previews/charts.pptx` and 20 SVG previews. The [Office.js example](examples/officejs.ts) combines [chart specs](examples/charts.ts) with PowerPoint text and shapes on 19 slides. It uses the SDK license from `REDUCTO_API_KEY` or `~/.reducto/config.yaml`. For SVG alone, run `pnpm examples:svg`. The [library guide](docs/library.md) covers layer composition, overlays, SVG and PowerPoint. The package build checks that only the PowerPoint entry imports the Office SDK.

## Run

Set `REDUCTO_NPM_TOKEN` and `REDUCTO_API_KEY` (see the [root README](../README.md#keys) for where to get them):

```sh
export REDUCTO_NPM_TOKEN=rnpm_...
export REDUCTO_API_KEY=...
pnpm install
pnpm dev # http://localhost:5191
```

`vite.config.ts` mounts `licenseProxy` at `/reducto` and falls back to `api_key` in `~/.reducto/config.yaml` if `REDUCTO_API_KEY` is unset.

## Layout

- `src/core/`: headless chart API (`ChartDeck`, `insertChart`, specs, catalog, validation), no DOM dependencies.
  `src/core/chart/` is the chart kernel (layout, text, scales, label placement, emit); charts in `src/core/components/`
  are pure `state -> Scene` functions. See `docs/chart-kernel.md`.
- `src/sheet/`: a chart's datasheet to and from a workbook range.
- `src/excel/`: headless Excel links: charts read from workbook ranges, `updateLinks`, `breakLink`, cell-linked text.
- `docs/agent-actions.md`: each chart action and the code that does it.
- `skills/consulting-charts/`: an agent skill for making these charts headless in any `@reductoai/pptx` project (see below).
- `src/editor/`: custom component mounts, Excel datasheet sync, agenda sync, and connector sync.
- `src/app/`: Svelte 5 studio UI.
- `test/`: behaviour tests; `test/scene-invariants.test.ts` checks the layout invariants over seeded variants of every chart (`test/support/cases.ts`).

## Agent skill

`skills/consulting-charts/` is a self-contained [agent skill](https://agentskills.io): instructions, one reference per
chart kind, and the headless API as a single bundled file. Copy the folder into your agent's skills directory
(for example `.claude/skills/` or `.agents/skills/`), and an agent working in any project with `@reductoai/pptx`
can add charts to decks from a Node script, with no editor or browser.

The bundle and the references are generated from `src/core`; run `pnpm build:skill` after changing it.

## Fonts

The editors ship with `@reductoai/portable-fonts`. This app also bundles Aptos in `fonts/` because Aptos has been Office's default font since 2023. Aptos is a Microsoft font, not open source. Check your Microsoft license before redistributing or serving it publicly, or remove `fonts/` to fall back to the portable fonts.
