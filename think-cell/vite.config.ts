/**
 * think-cell-inspired PowerPoint studio on Svelte 5 + @ui-sdk/svelte + @reductoai/pptx-editor + @reductoai/xlsx-editor.
 *
 *   pnpm dev     dev server on :5191 (licenseProxy reads REDUCTO_API_KEY or ~/.reducto/config.yaml)
 *   pnpm build   static bundle in dist/
 */
import { execFileSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import type { IncomingMessage } from "node:http";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { licenseProxy } from "@reductoai/pptx/license-proxy";
import { svelte } from "@sveltejs/vite-plugin-svelte";
import { defineConfig, type Plugin } from "vite";

const APP_ROOT = fileURLToPath(new URL(".", import.meta.url));
const FONTS = join(
  dirname(createRequire(import.meta.url).resolve("@reductoai/portable-fonts/package.json")),
  "files",
);
/** Fonts this app ships beyond the portable profile (Aptos); served and emitted at /fonts beside them. */
const APP_FONTS = join(APP_ROOT, "fonts");

/** The demo's Office font mirror (font-table.json + fonts/), from FONT_MIRROR or apps/demo/public in any worktree. */
function fontMirror(): string | undefined {
  const candidates = [process.env.FONT_MIRROR, join(APP_ROOT, "../demo/public")];
  try {
    const common = execFileSync(
      "git",
      ["rev-parse", "--path-format=absolute", "--git-common-dir"],
      {
        cwd: APP_ROOT,
        encoding: "utf8",
      },
    ).trim();
    candidates.push(join(dirname(common), "apps/demo/public"));
  } catch {}
  return candidates.find((d) => d && existsSync(join(d, "font-table.json")));
}
const MIRROR = fontMirror();

function apiKey(): string | undefined {
  if (process.env.REDUCTO_API_KEY) return process.env.REDUCTO_API_KEY;
  const config = join(homedir(), ".reducto", "config.yaml");
  if (!existsSync(config)) return undefined;
  const line = /^api_key:\s*["']?([^"'\s]+)/m.exec(readFileSync(config, "utf8"));
  return line?.[1];
}

function body(req: IncomingMessage): Promise<Buffer> {
  const chunks: Buffer[] = [];
  return new Promise((done, fail) => {
    req.on("data", (chunk: Buffer) => chunks.push(chunk));
    req.on("end", () => done(Buffer.concat(chunks)));
    req.on("error", fail);
  });
}

const license: Plugin = {
  name: "think-cell-license",
  configureServer(server) {
    const key = apiKey();
    if (!key) {
      server.config.logger.warn(
        "no REDUCTO_API_KEY or ~/.reducto/config.yaml: the editor opens nothing",
      );
    }
    const proxy = licenseProxy({ apiKey: key });
    server.middlewares.use("/reducto", async (req, res, next) => {
      if (req.method !== "POST") return next();
      try {
        const reply = await proxy(
          new Request(`http://localhost/reducto${req.url ?? ""}`, {
            method: "POST",
            headers: { "content-type": req.headers["content-type"] ?? "text/plain" },
            body: new Uint8Array(await body(req)),
          }),
        );
        res.statusCode = reply.status;
        res.setHeader("content-type", reply.headers.get("content-type") ?? "application/json");
        res.end(Buffer.from(await reply.arrayBuffer()));
      } catch (error) {
        next(error);
      }
    });
  },
};

const portableFonts: Plugin = {
  name: "think-cell-fonts",
  configureServer(server) {
    // Dev only: the 800MB Office mirror is never bundled; the app falls back to the portable fonts.
    server.middlewares.use((req, res, next) => {
      const m = /^\/mirror\/(font-table\.json|fonts\/[\w.-]+\.ttf)$/.exec(
        req.url?.split("?")[0] ?? "",
      );
      if (!m || !MIRROR) return next();
      try {
        const json = m[1]!.endsWith(".json");
        res.setHeader("content-type", json ? "application/json" : "font/ttf");
        if (!json) res.setHeader("cache-control", "public, max-age=31536000, immutable");
        res.end(readFileSync(join(MIRROR, m[1]!)));
      } catch {
        next();
      }
    });
    server.middlewares.use((req, res, next) => {
      const m = /^\/fonts\/([\w.-]+\.ttf)$/.exec(req.url?.split("?")[0] ?? "");
      if (!m) return next();
      try {
        res.setHeader("content-type", "font/ttf");
        const own = join(APP_FONTS, m[1]!);
        res.end(readFileSync(existsSync(own) ? own : join(FONTS, m[1]!)));
      } catch {
        next();
      }
    });
  },
  generateBundle() {
    for (const dir of [FONTS, APP_FONTS])
      for (const file of readdirSync(dir).filter((f) => f.endsWith(".ttf")))
        this.emitFile({
          type: "asset",
          fileName: `fonts/${file}`,
          source: readFileSync(join(dir, file)),
        });
  },
};

export default defineConfig({
  root: APP_ROOT,
  base: "./",
  publicDir: false,
  plugins: [svelte(), license, portableFonts],
  worker: { format: "es" },
  build: { chunkSizeWarningLimit: 4000, target: "es2022" },
  server: { port: 5191, fs: { allow: [APP_ROOT] } },
});
