import { Config, Context, Effect, Layer, Option, Redacted } from "effect";
import { randomBytes } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { ensureKeys } from "./keys.ts";

const trim = (url: string) => url.replace(/\/+$/, "");

export type AppConfigShape = {
  readonly port: number;
  /** The public origin people and agents reach, e.g. http://localhost:8787. */
  readonly appUrl: string;
  /** The docserver as this server reaches it. */
  readonly docserverUrl: string;
  readonly dataDir: string;
  readonly webDir: string;
  readonly reductoApiKey: Option.Option<Redacted.Redacted>;
  readonly sessionSecret: Uint8Array;
  /** Where the browser reaches the docserver; tabs open their live socket there. */
  readonly docserverPrivateKey: string;
};

export class AppConfig extends Context.Service<AppConfig, AppConfigShape>()("office/AppConfig") {}

/** A secret kept in the data volume, so restarts keep everyone's id. */
function keptSecret(dataDir: string, name: string): Uint8Array {
  const path = join(dataDir, name);
  if (existsSync(path)) return new Uint8Array(readFileSync(path));
  const fresh = randomBytes(32);
  writeFileSync(path, fresh, { mode: 0o600 });
  return new Uint8Array(fresh);
}

export const AppConfigLive = Layer.effect(
  AppConfig,
  Effect.gen(function* () {
    const port = yield* Config.Port("PORT").pipe(Config.withDefault(8787));
    const appUrl = trim(yield* Config.String("APP_URL").pipe(Config.withDefault(`http://localhost:${port}`)));
    const docserverUrl = trim(
      yield* Config.String("DOCSERVER_URL").pipe(Config.withDefault("http://localhost:8080")),
    );
    const dataDir = yield* Config.String("DATA_DIR").pipe(Config.withDefault("./data"));
    const webDir = yield* Config.String("WEB_DIR").pipe(Config.withDefault("./dist/web"));
    const reductoApiKey = yield* Config.option(Config.Redacted("REDUCTO_API_KEY"));
    const inlineKey = yield* Config.option(Config.String("DOCSERVER_PRIVATE_KEY"));
    const keysDir = yield* Config.String("KEYS_DIR").pipe(Config.withDefault(""));
    const secret = yield* Config.option(Config.String("SESSION_SECRET"));
    mkdirSync(dataDir, { recursive: true });
    const sessionSecret =
      Option.isSome(secret) && secret.value.length >= 16
        ? new TextEncoder().encode(secret.value)
        : keptSecret(dataDir, "session.key");
    return AppConfig.of({
      port,
      appUrl,
      docserverUrl,
      dataDir,
      webDir,
      reductoApiKey,
      sessionSecret,
      docserverPrivateKey: Option.isSome(inlineKey) && inlineKey.value.trim()
        ? inlineKey.value.replace(/\\n/g, "\n")
        : ensureKeys(keysDir || join(dataDir, "keys")).privatePem,
    });
  }),
);
