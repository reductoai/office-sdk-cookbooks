# consulting-charts

- Standalone Svelte 5 pnpm root (own `pnpm-workspace.yaml`), installing the published `@reductoai/pptx`, `pptx-editor`, `xlsx`, and `xlsx-editor` from `npm.reducto.ai`.
- Install: `REDUCTO_NPM_TOKEN=<your token> pnpm install`
- Run: `pnpm dev` (port 5191). The dev server mounts `licenseProxy` at `/reducto`.
- Check: `pnpm typecheck`, `pnpm build`

# Layout

- `src/core/`: the headless API (`index.ts` is its entry): chart definitions, specs, catalog, validation,
  `insertChart` and the `ChartDeck` builder. It imports only itself, `zod` (the state schemas),
  `@reductoai/pptx/components` and `@reductoai/pptx/officejs`, and touches no DOM (`test/boundaries.test.ts`). It becomes the npm package
- `src/sheet/`: the headless datasheet: a chart's state to and from a workbook range, laid out as a datasheet grid
- `src/excel/`: headless Excel links: charts, tables and text from workbook ranges, link update and break
- `src/core`, `src/sheet` and `src/excel` are the agent surface: no editor, studio or DOM imports (`test/boundaries.test.ts`).
  Every chart action is a call here first (`docs/agent-actions.md`; `test/*-actions.test.ts`)
- `src/editor/`: editor glue (human surface): each component's `mount` view (`components.ts`), the browser
  workbook store, datasheet sync, agenda and connector sync
- `src/app/`: the Svelte studio
- Charts are pure `state -> Scene` on the kernel in `src/core/chart/` (`docs/chart-kernel.md`); only `chart/emit.ts`
  draws. No layout numbers in chart code: theme tokens only (`test/no-layout-literals.test.ts`)
- Tests: `pnpm test` (plain Node runs the TypeScript sources, so they use only erasable syntax). `test/scene-invariants.test.ts` runs
  seeded variants of every chart case in `test/support/cases.ts`; a new chart gets a case there
- A chart's number format is its state's `locale` and `grouping`, printed through `Intl` (`chart/intl.ts`, cached formatters); never a
  module default: a render runs in the chart's own style (`withNumberStyle`)
- `skills/consulting-charts/`: the agent skill for headless use next to `@reductoai/pptx`. Its bundle, its
  `references/` and the chart table in `SKILL.md` are generated from `src/core` by `pnpm build:skill`
  (`skills/build.ts`); rerun it after changing `src/core` or `docs/agent-actions.md`. `test/skill.test.ts` fails
  when they are stale, and runs every example in `SKILL.md`

# ui-sdk

- Before using ui-sdk, follow the `ui-sdk` skill if it's installed, and read `node_modules/@ui-sdk/svelte/docs/llms.txt`.
- To build a new component, also search `node_modules/@ui-sdk/svelte/docs/core.md` by heading, and read `rendering.md` next to it.
