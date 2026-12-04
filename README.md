# office-sdk-cookbooks

Example apps built on the published `@reductoai/*` Office SDK packages.

| Folder | What it shows |
| --- | --- |
| [`docserver-demo/`](./docserver-demo) | A multi-user file app on top of docserver: file storage, sharing, live presence, history. |
| [`local-demo/`](./local-demo) | A local-only React + Vite app that opens docx, pptx and xlsx in the editors, with a ui-sdk toolbar docked top, left or right. |
| [`think-cell/`](./think-cell) | A Svelte 5 PowerPoint studio with a think-cell style chart library (waterfall, Marimekko, Sankey and more) and an embedded Excel datasheet. |

Each folder is its own project. The packages install from `npm.reducto.ai`, so set `REDUCTO_NPM_TOKEN` (or copy `.npmrc.example`) before running `install`.

## Fonts

The editors ship with `@reductoai/portable-fonts`, which are open fonts that stand in for the Office fonts. That set has no Aptos, which is the Office default since 2023, so `local-demo` and `think-cell` add the Aptos families (Aptos, Aptos Display, Aptos Narrow) from `fonts/`. The Vite build copies them into `dist/fonts` next to the portable fonts, and `src/aptos.ts` adds them to the font table each editor uses. In `local-demo`, Word documents use a custom session worker (`src/docx-worker.ts`) because the built-in worker only knows the portable fonts.

**Licensing note:** Aptos is a Microsoft font, not an open-source one. The files here come from a Microsoft Office install. Check that your use is covered by your Microsoft license before you redistribute these files or serve them from a public site. Remove `fonts/` to fall back to the portable fonts only.

## Deploying `local-demo` and `think-cell`

Each app is a Cloudflare Worker (`wrangler.jsonc` + `worker.ts`). The Worker serves `dist/` and answers the editors' license calls at `/reducto` with `licenseProxy`, so the API key stays on the server.

There are no GitHub workflows and no GitHub secrets. Deploys run through Cloudflare's Git integration (Workers Builds). Set up each app once in the Cloudflare dashboard:

1. Workers & Pages → Create → Import a repository → `reductoai/office-sdk-cookbooks`.
2. Root directory: `local-demo` (or `think-cell`). Build command: `pnpm run build`. Deploy command: `npx wrangler deploy`.
3. Build variable: `REDUCTO_NPM_TOKEN` (used by `pnpm install`).
4. Worker secret: `REDUCTO_API_KEY` (Settings → Variables and Secrets, or `npx wrangler secret put REDUCTO_API_KEY`).

Every push to `main` then deploys. Pushes to other branches get preview URLs.

Manual deploy from your machine: `pnpm run deploy`. Local Worker test: put `REDUCTO_API_KEY=...` in `.dev.vars` (gitignored), then `pnpm build && npx wrangler dev`.
