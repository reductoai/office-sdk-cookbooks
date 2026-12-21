# office-sdk-cookbooks

Example apps built on the published `@reductoai/*` [Reducto Office SDK](https://docs.reducto.ai/office) packages.

| App | What it shows | Access |
| --- | --- | --- |
| [`docx-collab/`](./docx-collab) | Edit one DOCX in two tabs with Yjs, Liveblocks and live cursors. | Self-serve with a Liveblocks development project |
| [`local-demo/`](./local-demo) | Local-only React + Vite app opening `.docx`, `.pptx`, and `.xlsx` in the browser editors with OPFS storage and a dockable toolbar. | Self-serve |
| [`consulting-charts/`](./consulting-charts) | Svelte 5 PowerPoint studio with a consulting-style chart library (waterfall, Marimekko, Sankey, Gantt, etc.) and an embedded Excel datasheet. | Self-serve |
| [`docserver-demo/`](./docserver-demo) | Multi-user file app on top of the Reducto Document server: storage, sharing, live presence, history, and agent `exec`. | [On request](https://docs.reducto.ai/office/document-server) |

## Keys

Every app needs two keys from the same Reducto organization (see [Licensing setup](https://docs.reducto.ai/office/licensing/setup)):

| Key | Used for | Where to get it |
| --- | --- | --- |
| `REDUCTO_NPM_TOKEN` (`rnpm_…`) | Downloading `@reductoai/*` packages from `npm.reducto.ai` during install. | [Studio → Office SDK](https://studio.reducto.ai/office-sdk) |
| `REDUCTO_API_KEY` | Verifying your license at runtime through each app's backend `licenseProxy` (`/reducto`). | [Studio → API Keys](https://studio.reducto.ai/api-keys) |

## Quickstart

For [DOCX collaboration](./docx-collab), add a Liveblocks development public key and follow the [two-tab demo](./docx-collab#run-locally).

`local-demo` and `consulting-charts` are standalone `pnpm` projects whose `.npmrc` reads `REDUCTO_NPM_TOKEN`:

```sh
cd local-demo # or consulting-charts
export REDUCTO_NPM_TOKEN=rnpm_...
export REDUCTO_API_KEY=...
pnpm install
pnpm dev
```

In local dev, `vite.config.ts` mounts `licenseProxy` at `/reducto` and falls back to `api_key` in `~/.reducto/config.yaml` if `REDUCTO_API_KEY` is unset.

For `docserver-demo`, see [`docserver-demo/README.md`](./docserver-demo/README.md) (requires `docker login oci.reducto.ai`).

## Resources

- [Office SDK overview](https://docs.reducto.ai/office)
- [Office SDK quickstart](https://docs.reducto.ai/office/quickstart)
- [Licensing setup](https://docs.reducto.ai/office/licensing/setup) · [How licensing works](https://docs.reducto.ai/office/licensing/overview) · [Troubleshooting](https://docs.reducto.ai/office/licensing/troubleshooting)
- [Document server](https://docs.reducto.ai/office/document-server)
- Format guides: [Word (`.docx`)](https://docs.reducto.ai/office/docx/getting-started/overview) · [PowerPoint (`.pptx`)](https://docs.reducto.ai/office/pptx/getting-started/overview) · [Excel (`.xlsx`)](https://docs.reducto.ai/office/xlsx/getting-started/overview)
- [Hosted Reducto Office](https://office.reducto.ai/)
