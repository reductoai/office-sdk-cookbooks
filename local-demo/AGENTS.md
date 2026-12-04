# local-demo

- A standalone pnpm root (own `pnpm-workspace.yaml`). It installs the published `@reductoai/*` packages from
  `npm.reducto.ai`
- Install: `REDUCTO_NPM_TOKEN=<your token> pnpm install`
- Run: `pnpm dev` (port 5190). The dev server mounts `licenseProxy` at `/reducto` with `REDUCTO_API_KEY`, else
  `api_key` from `~/.reducto/config.yaml`
- Check: `pnpm typecheck`, `pnpm build`

# ui-sdk

- Before you use ui-sdk, follow the `ui-sdk` skill if it is installed, and read
  `node_modules/@ui-sdk/react/docs/llms.txt`
- To build a new component, also search `node_modules/@ui-sdk/react/docs/core.md` by heading, and read
  `rendering.md` in the same folder
