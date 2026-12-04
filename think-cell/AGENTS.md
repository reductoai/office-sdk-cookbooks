# think-cell

- Standalone Svelte 5 pnpm root (own `pnpm-workspace.yaml`), installing the published `@reductoai/pptx`, `pptx-editor`, `xlsx`, and `xlsx-editor` from `npm.reducto.ai`.
- Install: `REDUCTO_NPM_TOKEN=<your token> pnpm install`
- Run: `pnpm dev` (port 5191). The dev server mounts `licenseProxy` at `/reducto`.
- Check: `pnpm typecheck`, `pnpm build`

# Layout

- `src/core/`: the headless API (`index.ts` is its entry): chart definitions, specs, catalog, validation,
  `insertThinkCellChart` and the `ThinkCellDeck` builder. It imports only itself, `@reductoai/pptx/components`
  and `@reductoai/pptx/officejs`, and touches no DOM (`test/boundaries.test.ts`). It becomes the npm package
- `src/editor/`: editor glue: each component's `mount` view (`components.ts`), datasheet sync, agenda and connector sync
- `src/app/`: the Svelte studio
- A chart's number format is its state's `numberFormat`; never a module global

# ui-sdk

- Before using ui-sdk, follow the `ui-sdk` skill if it's installed, and read `node_modules/@ui-sdk/svelte/docs/llms.txt`.
- To build a new component, also search `node_modules/@ui-sdk/svelte/docs/core.md` by heading, and read `rendering.md` next to it.
