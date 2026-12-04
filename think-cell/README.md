# think-cell

A Svelte 5 PowerPoint studio built on `@reductoai/pptx`, `@reductoai/pptx-editor`, `@reductoai/xlsx`, and `@reductoai/xlsx-editor`, with a think-cell-style chart library (waterfall, Marimekko, Sankey, Gantt, tornado, etc.) and an embedded Excel datasheet.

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

- `src/core/`: headless chart API (`ThinkCellDeck`, `insertThinkCellChart`, specs, catalog, validation), no DOM dependencies.
- `src/editor/`: custom component mounts, Excel datasheet sync, agenda sync, and connector sync.
- `src/app/`: Svelte 5 studio UI.

## Fonts

The editors ship with `@reductoai/portable-fonts`. This app also bundles Aptos in `fonts/` because Aptos has been Office's default font since 2023. Aptos is a Microsoft font, not open source. Check your Microsoft license before redistributing or serving it publicly, or remove `fonts/` to fall back to the portable fonts.
