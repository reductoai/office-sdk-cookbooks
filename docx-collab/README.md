# DOCX collaboration with Liveblocks

Two people can edit one Word document, see each other's cursors and undo their own edits.
The app opens straight into the document with [local-demo’s floating toolbar](../local-demo). It pins the DOCX and editor nightlies for the `collaboration` prop.

## Run locally

Use a dedicated [Liveblocks development project](https://liveblocks.io/dashboard) with a public key.
Anyone with that key can access the project's public rooms. Use test content only.

```sh
cd docx-collab
export REDUCTO_NPM_TOKEN=rnpm_...
export REDUCTO_API_KEY=...
export LIVEBLOCKS_PUBLIC_KEY=pk_dev_...
pnpm install
pnpm dev
```

Open [localhost:5192](http://localhost:5192), then select **Open another editor** beside your name.
Type in each tab and undo in one. The other writer's text stays. Reload either tab to rejoin.
Restarting the dev server starts a fresh room. Previous edits remain in the Liveblocks project.

To test a build, run `pnpm build && pnpm preview`. Vite serves both the room configuration and the license proxy.

## How it works

- [Vite](./vite.config.ts) creates a blank DOCX and one Yjs seed per room. Each tab gets the same bytes and its own block of Word IDs.
- [The client](./src/session.ts) joins Liveblocks, gets the [Yjs provider](https://liveblocks.io/docs/api-reference/liveblocks-yjs) and applies that seed. Replaying the same update is safe.
- [The editor](./src/main.tsx) receives `collaboration={yjs({ provider, original, writer })}`. Liveblocks carries the edits and cursor presence.

For private documents, use [server authentication](https://liveblocks.io/docs/authentication) and persist the room ID, original file, seed and writer allocations.
