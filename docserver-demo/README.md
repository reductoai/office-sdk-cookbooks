# Office

Live Word, PowerPoint and Excel files that people and agents edit together. A self-hosted clone of
Reducto Office, built only from published packages:

- **Server**: Effect (`effect`, `effect/http`, `@effect/sql-sqlite-node`) on Node 24, in `server/`.
- **Web**: Svelte 5 with `@ui-sdk/svelte` and the `@reductoai/{docx,pptx,xlsx}-editor` mounts, in `web/`.
- **Documents**: the Reducto document server (`oci.reducto.ai/docserver`), which keeps every file live,
  runs agent code (`exec`) and merges the edits of each tab.

## Run

The Document server image (`oci.reducto.ai/docserver`) is available on request. See the [Document server docs](https://docs.reducto.ai/office/document-server) to request access, and the [root README](../README.md#keys) for where to get your install token and API key.

1. Copy `.npmrc.example` to `.npmrc` and set your `npm.reducto.ai` install token.
2. Copy `.env.example` to `.env` and set `REDUCTO_API_KEY`.
3. Log in to the image registry once: `docker login oci.reducto.ai`.
4. Run `docker compose up --build`, then open http://localhost:8787.

There is no sign-in. Each browser gets an id in a signed cookie and a random name, such as "Amber Otter".
Change the name from the menu at the top right of the home page. A file is private until its owner sets
link access in Share.

Compose starts three services. Only the app has a port:

| Service | What it does |
| --- | --- |
| `keys` | Makes the ES256 pair once. The app signs docserver tokens with it; the docserver trusts its public half. |
| `docserver` | The live documents, on the `docs` volume. Its docd process runs agent code in a sandbox. |
| `app` | The web app, the file directory (SQLite on the `data` volume), history and sharing. |

## How a tab stays live

Each editor syncs its document itself: the page calls the editor package's `connectDocserver`
(`web/file/live/session.ts`), which loads the docserver's copy and sends and merges every edit, cursor and
agent run. The app stays in charge of who gets in:

- `GET /f/:id/token` signs a short-lived docserver token for the file: `read` for a viewer, `write` for an
  editor. The editor asks again on every reconnect.
- `/docs/:id/content`, `/docs/:id/ops` and the `/docs/:id/live` socket pass through to the docserver as is,
  so the docserver needs no port of its own.
- `/f/:id/ws` carries what the app adds: version history, the activity log and agent runs (`server/live.ts`).

## Agents

There is no MCP server. An agent uses plain HTTP: `GET $APP_URL/api/me` gives it a cookie of its own, and
it can then reach its own files and files shared by link. `POST $APP_URL/f/<id>/exec` with JSON
`{"code": "<js>", "agent": "<name>", "intent": "<what it does>"}` runs code against the live file.
Each file in `GET $APP_URL/api/files` also lists its `documentUrl`, `pdfUrl` and `assetsUrl` (`PUT` a picture there
for exec to read).

## Develop

```sh
npm install
docker compose -f compose.yaml -f compose.dev.yaml up -d docserver          # :8080
REDUCTO_API_KEY=... DOCSERVER_URL=http://localhost:8080 npm run dev   # :8787
npm run dev:web                                                       # :5180, proxies to :8787
npm run check
```
