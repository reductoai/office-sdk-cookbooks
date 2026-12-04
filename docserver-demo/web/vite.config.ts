import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { svelte } from "@sveltejs/vite-plugin-svelte";
import { defineConfig } from "vite";

const WEB_ROOT = fileURLToPath(new URL(".", import.meta.url));
const BACKEND = process.env.BACKEND ?? "http://localhost:8787";
const proxied = ["/f/", "/docs/", "/api/", "/reducto/", "/fonts/"];

export default defineConfig({
  root: WEB_ROOT,
  publicDir: resolve(WEB_ROOT, "public"),
  plugins: [svelte()],
  worker: { format: "es" },
  optimizeDeps: { exclude: ["@reductoai/docx", "@reductoai/pptx", "@reductoai/xlsx"] },
  build: {
    outDir: resolve(WEB_ROOT, "../dist/web"),
    emptyOutDir: true,
    chunkSizeWarningLimit: 4000,
    target: "es2022",
  },
  experimental: {
    renderBuiltUrl: (_, { hostType }) => (hostType === "js" ? { relative: true } : undefined),
  },
  server: {
    port: 5180,
    proxy: Object.fromEntries(
      proxied.map((path) => [path, { target: BACKEND, changeOrigin: true, ws: path === "/f/" || path === "/docs/" }]),
    ),
  },
});
