import { randomUUID } from "node:crypto";
import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { buffer } from "node:stream/consumers";
import { blankDocumentBytes } from "@reductoai/docx/blank";
import react from "@vitejs/plugin-react";
import { defineConfig, loadEnv, type PreviewServer, type ViteDevServer } from "vite";
import type { SessionInfo } from "./src/session.ts";

async function serve({ middlewares, config }: ViteDevServer | PreviewServer) {
  const { LIVEBLOCKS_PUBLIC_KEY: publicApiKey } = loadEnv(
    config.mode,
    config.envDir,
    "LIVEBLOCKS_PUBLIC_KEY",
  );
  if (!publicApiKey?.startsWith("pk_dev_"))
    throw new Error(
      "Set LIVEBLOCKS_PUBLIC_KEY to the public key of a Liveblocks development project.",
    );

  const path = join(homedir(), ".reducto", "config.yaml");
  if (!process.env.REDUCTO_API_KEY && existsSync(path)) {
    const key = /^api_key:\s*["']?([^"'\s]+)/m.exec(readFileSync(path, "utf8"))?.[1];
    if (key) process.env.REDUCTO_API_KEY = key;
  }

  // The SDK reads REDUCTO_API_KEY when its modules load.
  const { licenseProxy } = await import("@reductoai/docx/license-proxy");
  const { createYjsSeed } = await import("@reductoai/docx/yjs");
  const proxy = licenseProxy();
  middlewares.use("/reducto", async (req, res, next) => {
    if (req.method !== "POST") return next();
    try {
      const reply = await proxy(
        new Request(`http://localhost/reducto${req.url}`, {
          method: "POST",
          body: new Uint8Array(await buffer(req)),
        }),
      );
      res.writeHead(reply.status, { "Content-Type": "application/json" });
      res.end(Buffer.from(await reply.arrayBuffer()));
    } catch (error) {
      next(error);
    }
  });

  // Every tab replays the same seed, even if two people join an empty room together.
  const roomId = `docx-${randomUUID()}`;
  const bytes = await blankDocumentBytes();
  const original = Buffer.from(bytes).toString("base64");
  const seed = Buffer.from(await createYjsSeed(bytes)).toString("base64");
  let block = 0;
  middlewares.use("/session", (req, res, next) => {
    if (req.method !== "POST") return next();
    res.writeHead(200, { "Content-Type": "application/json", "Cache-Control": "no-store" });
    const session: SessionInfo = { publicApiKey, roomId, original, seed, block: ++block };
    res.end(JSON.stringify(session));
  });
}

export default defineConfig({
  plugins: [react(), { name: "docx-room", configureServer: serve, configurePreviewServer: serve }],
  publicDir: "node_modules/@reductoai/portable-fonts/files",
  server: { port: 5192, strictPort: true },
  worker: { format: "es" },
  resolve: { dedupe: ["yjs"] },
});
