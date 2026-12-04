# local-demo

A local-only React + Vite app that opens `.docx`, `.pptx`, and `.xlsx` files in `@reductoai/{docx,pptx,xlsx}-editor`, with OPFS file storage, IndexedDB metadata, and a dockable `ui-sdk` toolbar.

## Run

Set `REDUCTO_NPM_TOKEN` and `REDUCTO_API_KEY` (see the [root README](../README.md#keys) for where to get them):

```sh
export REDUCTO_NPM_TOKEN=rnpm_...
export REDUCTO_API_KEY=...
pnpm install
pnpm dev # http://localhost:5190
```

`vite.config.ts` mounts `licenseProxy` at `/reducto` and falls back to `api_key` in `~/.reducto/config.yaml` if `REDUCTO_API_KEY` is unset.

## Fonts

The editors ship with `@reductoai/portable-fonts`. This app also bundles Aptos in `fonts/` because Aptos has been Office's default font since 2023. Aptos is a Microsoft font, not open source. Check your Microsoft license before redistributing or serving it publicly, or remove `fonts/` to fall back to the portable fonts.
