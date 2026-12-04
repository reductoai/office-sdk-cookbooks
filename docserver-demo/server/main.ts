import { NodeHttpServer, NodeRuntime } from "@effect/platform-node";
import { licenseProxy } from "@reductoai/docx/license-proxy";
import { Effect, Layer, Option, Redacted } from "effect";
import { HttpMiddleware, HttpRouter, HttpServerRequest, HttpServerResponse, HttpStaticServer } from "effect/http";
import { createServer } from "node:http";
import { fileURLToPath } from "node:url";
import { ApiRoutes } from "./api.ts";
import { Auth, IdentityMiddleware } from "./auth.ts";
import { AppConfig, AppConfigLive } from "./config.ts";
import { SqlLive } from "./db.ts";
import { Docserver } from "./docserver.ts";
import { FileRoutes } from "./file-routes.ts";
import { Files } from "./files.ts";
import { History } from "./history.ts";
import { Hub } from "./hub.ts";
import { LiveRoutes } from "./live.ts";
import { request } from "./http.ts";
import { Ops } from "./ops.ts";
import { Pdf } from "./pdf.ts";

const CORS = {
  "access-control-allow-origin": "*",
  "access-control-allow-methods": "POST, OPTIONS",
  "access-control-allow-headers": "Content-Type",
  "access-control-max-age": "86400",
};

/** The browser's license checks, with the API key the browser never sees. */
const license = Effect.gen(function* () {
  const config = yield* AppConfig;
  const req = yield* request;
  if (req.method === "OPTIONS") return HttpServerResponse.empty({ status: 204, headers: CORS });
  const apiKey = Option.map(config.reductoApiKey, Redacted.value);
  const proxy = licenseProxy(Option.isSome(apiKey) ? { apiKey: apiKey.value } : {});
  const web = yield* HttpServerRequest.toWeb(req).pipe(Effect.orDie);
  const res = yield* Effect.promise(() => proxy(web));
  const headers = new Headers(res.headers);
  for (const [key, value] of Object.entries(CORS)) headers.set(key, value);
  return HttpServerResponse.fromWeb(new Response(res.body, { status: res.status, headers }));
});

const SiteRoutes = HttpRouter.addAll([
  HttpRouter.route("GET", "/health", Effect.succeed(HttpServerResponse.text("ok"))),
  HttpRouter.route("*", "/reducto/*", license),
]);

const StaticRoutes = Layer.unwrap(
  Effect.map(Effect.service(AppConfig), (config) =>
    HttpStaticServer.layer({ root: config.webDir, spa: true, index: "index.html" }),
  ),
);

const FONTS_DIR = fileURLToPath(new URL("../node_modules/@reductoai/portable-fonts/files", import.meta.url));

const FontRoutes = HttpStaticServer.layer({ root: FONTS_DIR, prefix: "/fonts", cacheControl: "public, max-age=31536000, immutable" });

const Services = Layer.mergeAll(Ops.layer, Pdf.layer).pipe(
  Layer.provideMerge(History.layer),
  Layer.provideMerge(Hub.layer),
  Layer.provideMerge(Auth.layer),
  Layer.provideMerge(Layer.mergeAll(Files.layer, Docserver.layer)),
  Layer.provideMerge(SqlLive),
  Layer.provideMerge(AppConfigLive),
);

const Routes = Layer.mergeAll(FontRoutes, ApiRoutes, FileRoutes, LiveRoutes, SiteRoutes, StaticRoutes, IdentityMiddleware);

const Server = Layer.unwrap(
  Effect.map(Effect.service(AppConfig), (config) =>
    HttpRouter.serve(Routes, { middleware: HttpMiddleware.logger }).pipe(
      Layer.provide(NodeHttpServer.layer(createServer, { port: config.port })),
    ),
  ),
);

Layer.launch(Server.pipe(Layer.provide(Services))).pipe(NodeRuntime.runMain);

